VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "mxMapsPaperFormats"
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
' Class name    : mxMapsPaperFormats
' Hierarchy     : ThisWorkbook > mxMaps > mxMapsPaperFormats
' Purpose       : Single source of truth for the supported paper formats
'                 (XlPaperSize -> dimensions and label)
'                 To add a format : add a Case in GetKnownPaperData
' Depends on    : mxMaps, gpcDictionary
'
'------------------------------------------------------------------------------


'--------------------------------------
' Methods
'--------------------------------------
' Public  IsSupported                   (ByVal eXlPaperSize As XlPaperSize) As Boolean  : True when the format is activated
' Public  GetLabel                      (ByVal eXlPaperSize As XlPaperSize) As String   : display label of a supported format
' Public  GetDimensionsPt               (ByVal eXlPaperSize As XlPaperSize, _
'                                        ByVal eOrient As XlPageOrientation, _
'                                        ByRef dblWidth As Double, _
'                                        ByRef dblHeight As Double) As Boolean          : oriented dimensions in points
' Public  GetSupportedList              () As Variant                                   : keys of the supported formats
' Private PaperData                     () As gpcDictionary                             : lazy single accessor of the table
' Private InitPaperData                 ()                                              : builds the table from the known formats
' Private GetKnownPaperData             (ByVal eXlPaperSize As XlPaperSize, _
'                                        ByRef dblLongCm As Double, _
'                                        ByRef dblShortCm As Double, _
'                                        ByRef sLabel As String) As Boolean             : single source of the formats data
'--------------------------------------

Option Explicit

'----- Class variables
Private coPaperData             As gpcDictionary

'----- Class constants
Private Const ciIDX_LONGCM      As Integer = 0
Private Const ciIDX_SHORTCM     As Integer = 1
Private Const ciIDX_LABEL       As Integer = 2


'----------------------------------------------------------
' Public methods
'----------------------------------------------------------

'----------------------------------------------------------
'-- Purpose       : True when the paper format is activated in the single source
'-- Prerequisites : none
'-- Invoked       : mxMapShapes>cpMpShpsEventsWatch_PageSetupChanged
'-- Args          : eXlPaperSize = the format to probe
'-- Returns       : Boolean
'----------------------------------------------------------
Public Function IsSupported(ByVal eXlPaperSize As XlPaperSize) As Boolean

    On Error GoTo ErrH:

    IsSupported = PaperData.Exists(eXlPaperSize)

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsPaperFormats.IsSupported", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Display label of a supported format (empty string when unsupported)
'-- Prerequisites : none
'-- Invoked       : mmodCustomRibbon>RCbMapLayoutPaperSizeGetItemID,
'                   >RCbMapLayoutPaperSizeGetItemLabel, >RCbMapLayoutPaperSizeGetSelectedItemID
'                   ; mxMapShapes>cpMpShpsEventsWatch_PageSetupChanged ;
'                   ufAddNewMapSource>UserForm_Activate
'-- Args          : eXlPaperSize = the format
'-- Returns       : the label ("A4", "A3", ...)
'----------------------------------------------------------
Public Function GetLabel(ByVal eXlPaperSize As XlPaperSize) As String

    On Error GoTo ErrH:

    If PaperData.Exists(eXlPaperSize) Then GetLabel = PaperData(eXlPaperSize)(ciIDX_LABEL)

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsPaperFormats.GetLabel", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Oriented dimensions of a supported format, in points
'-- Prerequisites : none
'-- Invoked       : Me>GetAspectRatio ; mxLegendShapes>GetLegendZoneRectangle ;
'                   mxMapFormatter>ScaleMap
'-- Args          : eXlPaperSize = the format ; eOrient = the orientation
'                   dblWidth / dblHeight = filled in place
'-- Returns       : True when the format is supported (False leaves the dimensions untouched)
'----------------------------------------------------------
Public Function GetDimensionsPt( _
    ByVal eXlPaperSize As XlPaperSize, _
    ByVal eOrient As XlPageOrientation, _
    ByRef dblWidth As Double, _
    ByRef dblHeight As Double) As Boolean

    On Error GoTo ErrH:

    Dim av As Variant
    Dim dblL As Double, dblS As Double

    If Not PaperData.Exists(eXlPaperSize) Then Exit Function
    
    av = PaperData(eXlPaperSize)
    dblL = Application.CentimetersToPoints(av(ciIDX_LONGCM))
    dblS = Application.CentimetersToPoints(av(ciIDX_SHORTCM))
    If eOrient = xlLandscape Then dblWidth = dblL: dblHeight = dblS Else dblWidth = dblS: dblHeight = dblL
    
    GetDimensionsPt = True

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsPaperFormats.GetDimensionsPt", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Keys of every supported format (XlPaperSize values)
'-- Prerequisites : none
'-- Invoked       : mmodCustomRibbon>RCbMapLayoutPaperSize, >RCbMapLayoutPaperSizeGetItemCount,
'                   >RCbMapLayoutPaperSizeGetItemID, >RCbMapLayoutPaperSizeGetItemLabel ;
'                   ufAddNewMapSource>UserForm_Activate
'-- Args          : none
'-- Returns       : Variant array of the supported XlPaperSize keys
'----------------------------------------------------------
Public Function GetSupportedList() As Variant

    On Error GoTo ErrH:

    GetSupportedList = PaperData.Keys

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsPaperFormats.GetSupportedList", Err.Description, Erl

End Function


'----------------------------------------------------------
' Private helpers
'----------------------------------------------------------

'----------------------------------------------------------
'-- Purpose       : Single accessor of the formats table, lazily built on first read
'-- Prerequisites : none
'-- Invoked       : Me>GetDimensionsPt, >GetLabel, >GetSupportedList, >IsSupported
'-- Args          : none
'-- Returns       : the formats gpcDictionary
'----------------------------------------------------------
Private Function PaperData() As gpcDictionary

    On Error GoTo ErrH:

    If coPaperData Is Nothing Then InitPaperData
    Set PaperData = coPaperData

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsPaperFormats.PaperData", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Builds the formats table : walks the XlPaperSize enum range and keeps
'                   the known formats only
'-- Prerequisites : none
'-- Invoked       : Me>PaperData
'-- Args          : none
'----------------------------------------------------------
Private Sub InitPaperData()

    On Error GoTo ErrH:

    Set coPaperData = New gpcDictionary

    Dim i           As Integer
    Dim dblLongCm   As Double, dblShortCm As Double
    Dim sLabel      As String

    For i = xlPaperLetter To xlPaperEnvelopeC65       'enum range 1 to 41
        If GetKnownPaperData(i, dblLongCm, dblShortCm, sLabel) Then
            coPaperData.Add i, Array(dblLongCm, dblShortCm, sLabel)
        End If
    Next i

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsPaperFormats.InitPaperData", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Single source of the supported formats data : add a Case here to
'                   activate a new format
'-- Prerequisites : none
'-- Invoked       : Me>InitPaperData
'-- Args          : eXlPaperSize = the probed format ; dblLongCm / dblShortCm / sLabel =
'                   filled in place when the format is known
'-- Returns       : True when the format is known
'----------------------------------------------------------
Private Function GetKnownPaperData( _
    ByVal eXlPaperSize As XlPaperSize, _
    ByRef dblLongCm As Double, _
    ByRef dblShortCm As Double, _
    ByRef sLabel As String) As Boolean

    On Error GoTo ErrH:

    Select Case eXlPaperSize
        Case xlPaperA4:     dblLongCm = 29.7:   dblShortCm = 21:    sLabel = "A4"
        Case xlPaperA3:     dblLongCm = 42:     dblShortCm = 29.7:  sLabel = "A3"
        'Case xlPaperLetter: dblLongCm = 27.94:  dblShortCm = 21.59: sLabel = "Letter"
        'Case xlPaperLegal:  dblLongCm = 35.56:  dblShortCm = 21.59: sLabel = "Legal"
        'Case xlPaperA5:     dblLongCm = 21:     dblShortCm = 14.85: sLabel = "A5"
        Case Else: Exit Function
    End Select
    GetKnownPaperData = True

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsPaperFormats.GetKnownPaperData", Err.Description, Erl

End Function

