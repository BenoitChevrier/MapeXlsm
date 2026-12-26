VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "mxMapsDisplayUtils"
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
' Class name    : mxMapsDisplayUtils
' Hierarchy     : ThisWorkbook > mxMaps > mxMapsDisplayUtils
' Purpose       : Color helpers : the Excel color-picker dialog, and the OKLCH to RGB
'                 conversion the palettes are built on
' Depends on    : mxMap, mxMapShapes, mxMapShapesEventsWatch
'
'------------------------------------------------------------------------------


'--------------------------------------
' Enumerations
'--------------------------------------
' Public  Enum peFCT_CLRPCK_OBJTYPES                                                     : the part of a target Excel's color dialog works on
'--------------------------------------

'--------------------------------------
' Methods
'--------------------------------------
' Public  PickNewColor                  (Optional ByVal dblOldColor As Double = xlNone) _
'                                                                             As Double : opens the color picker dialog
' Public  PickColorAndTransparency      (ByVal mxParentMap As mxMap, _
'                                        ByVal oHostShape As Shape, _
'                                        ByVal oChartElement As Object, _
'                                        ByVal ePart As peFCT_CLRPCK_OBJTYPES, _
'                                        ByRef lColor As Long, _
'                                        ByRef sglTransparency As Single) As Boolean    : opens Excel's color dialog on a target, reads back what it wrote
' Private ColorToRGB                    (ByVal iColor As Long, _
'                                        iR As Integer, iG As Integer, iB As Integer)   : splits a color into RGB components
' Public  OklchToRGB                    (ByVal dblL As Double, ByVal dblC As Double, _
'                                        ByVal dblHue As Double) As Long                : OKLCH to RGB, chroma brought into the sRGB gamut
' Public  MaxChroma                     (ByVal dblL As Double, _
'                                        ByVal dblHue As Double) As Double              : the highest chroma a lightness and hue can carry in sRGB
' Private OklchToLinearRGB              (L, C, hue, ByRef R, G, B)                      : OKLCH to linear sRGB, unclipped
' Private IsLinearRGBInGamut            (ByVal dblR, dblG, dblB As Double) As Boolean   : True when the three channels are in 0..1
' Private LinearToSrgb8                 (ByVal dblValue As Double) As Long              : linear channel to an 8-bit sRGB one
'
'--------------------------------------

Option Explicit

'----- Class constants
Private Const cdblPI                    As Double = 3.14159265358979
Private Const cdblGAMUT_TOLERANCE       As Double = 0.0001  'a channel this far outside 0..1 is rounding, not out of gamut
Private Const ciGAMUT_BISECTIONS        As Integer = 20     'chroma halvings when out of gamut : 2^-20 of the start, far below one 8-bit step
Private Const cdblCHROMA_SEARCH_MAX     As Double = 0.4     'above any sRGB chroma (0.37 at most) : where Me>MaxChroma starts
Private Const csMSO_FILLCOLORSDIALOG    As String = "ObjectFillMoreColorsDialog"                'ribbon ids, read in Excel.officeUI
Private Const csMSO_LINECOLORSDIALOG    As String = "ObjectBorderOutlineColorMoreColorsDialog"

'----- Public enumerations
Public Enum peFCT_CLRPCK_OBJTYPES
    peFCT_CLRPCK_OBJTYPE_FILL = 1
    peFCT_CLRPCK_OBJTYPE_LINE
End Enum


'----------------------------------------------------------
' Methods
'----------------------------------------------------------

'----------------------------------------------------------
'-- Purpose       : Opens the Excel color-picker dialog, seeded with an old color
'                   (or empty), and returns the chosen color without altering the palette.
'-- Prerequisites : none
'-- Invoked       : mxDataShapesFormatter>PickNewColor ; mxSectorShapes>SetSctShapesFontColor,
'                   >SetSctShapesValueFontColor ; mxUfCtrlEventsHFormatting2>BlnkSec
'-- Args          : dblOldColor - the current color (xlNone = none)
'-- Returns       : the chosen color, or dblOldColor if cancelled
'----------------------------------------------------------
Public Function PickNewColor(Optional ByVal dblOldColor As Double = xlNone) As Double

    On Error GoTo ErrH:

Const lBGColor          As Long = 13160660  'background color of dialogue
Const lColorIndexLast   As Long = 32        'index of last custom color in palette
Dim dblOriginalColor    As Double           'original color of color index 32
Dim iRGB_R              As Integer          'RGB values of the color that will be
Dim iRGB_G              As Integer          'displayed in the dialogue as
Dim iRGB_B              As Integer          'current color
  
    'save original palette color, because we don't really want to change it
    dblOriginalColor = ActiveWorkbook.Colors(lColorIndexLast)
    
    If dblOldColor = xlNone Then
        'get RGB values of background color, so the current color looks empty
        ColorToRGB lBGColor, iRGB_R, iRGB_G, iRGB_B
    Else
        'get RGB values of dblOldColor
        ColorToRGB dblOldColor, iRGB_R, iRGB_G, iRGB_B
    End If
    
    'call the color picker dialogue
        If Application.Dialogs(xlDialogEditColor).Show(lColorIndexLast, iRGB_R, iRGB_G, iRGB_B) = True Then
        ''OK' was pressed, so Excel automatically changed the palette
        'read the new color from the palette
        PickNewColor = ActiveWorkbook.Colors(lColorIndexLast)
        'reset palette color to its original value
        ActiveWorkbook.Colors(lColorIndexLast) = dblOriginalColor
    Else
        ''Cancel' was pressed, palette wasn't changed
        'return old color (or xlNone if no color was passed to the function)
        PickNewColor = dblOldColor
    End If
    
    Exit Function
    
ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsDisplayUtils.PickNewColor", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Opens Excel's own color dialog, the one with a transparency slider, on a shape or on
'                   an element of its chart, and reads back what the dialog wrote there
'-- Prerequisites : oHostShape is on the active sheet
'-- Invoked       : mxDataShapesFormatter>PickColorAndTransparency ; mxSectorShapes>SetSctShapesLineColor ;
'                   mxUfCtrlEventsHFormatting2>PickBackFrameColor
'-- Args          : mxParentMap     - the map, whose shapes watcher is suspended meanwhile
'                   oHostShape      - the shape, or the chart shape holding the element
'                   oChartElement   - ChartTitle, Point, DataLabel ; Nothing = the shape, its chart area for a chart
'                   ePart           - the fill or the line
'                   lColor          - [out] the color the target has after the dialog
'                   sglTransparency - [out] the transparency the target has after the dialog, 0 to 1
'-- Returns       : False when the dialog changed nothing : it was cancelled, or validated as it stood
'-- N.B           : ExecuteMso takes no argument and returns nothing : the dialog writes on the selection,
'                   and the code waits for it to close. Reading before and after is the only way to tell a
'                   cancel from an OK. A hidden shape refuses the selection, so it is shown for the time
'                   of the dialog
'----------------------------------------------------------
Public Function PickColorAndTransparency( _
    ByVal mxParentMap As mxMap, _
    ByVal oHostShape As Shape, _
    ByVal oChartElement As Object, _
    ByVal ePart As peFCT_CLRPCK_OBJTYPES, _
    ByRef lColor As Long, _
    ByRef sglTransparency As Single) As Boolean

    Err.Clear: On Error GoTo ErrH:

Dim oPrevious           As Object   'the selection to give back
Dim oTarget             As Object   'the shape, or the element's ChartFormat : both expose Fill and Line
Dim oPart               As Object   'FillFormat or LineFormat
Dim sDialog             As String
Dim lOldColor           As Long
Dim sglOldTransparency  As Single
Dim bOldVisible         As Boolean
Dim bHostWasHidden      As Boolean
Dim bWatchSuspended     As Boolean
Dim lErrNumber          As Long
Dim sErrSource          As String
Dim sErrDescription     As String
Dim lErrLine            As Long

    Set oPrevious = Selection
    mxParentMap.MapShapes.MapShapesEventsWatch.SuspendWatching
    bWatchSuspended = True
    If Not oHostShape.Visible Then
        bHostWasHidden = True
        oHostShape.Visible = msoTrue
    End If

'---- Selects the target
    If oChartElement Is Nothing Then
        If oHostShape.HasChart Then Set oChartElement = oHostShape.Chart.ChartArea
    End If
    If oChartElement Is Nothing Then
        oHostShape.Select
        Set oTarget = oHostShape
    Else
        oHostShape.Chart.Parent.Activate
        oChartElement.Select
        Set oTarget = oChartElement.Format
    End If

'---- Opens the dialog and reads what it wrote
    If ePart = peFCT_CLRPCK_OBJTYPE_FILL Then
        Set oPart = oTarget.Fill
        sDialog = csMSO_FILLCOLORSDIALOG
    Else
        Set oPart = oTarget.Line
        sDialog = csMSO_LINECOLORSDIALOG
    End If
    lOldColor = oPart.ForeColor.RGB
    sglOldTransparency = oPart.Transparency
    bOldVisible = oPart.Visible

    Application.CommandBars.ExecuteMso sDialog

    lColor = oPart.ForeColor.RGB
    sglTransparency = oPart.Transparency
    PickColorAndTransparency = lColor <> lOldColor Or sglTransparency <> sglOldTransparency Or CBool(oPart.Visible) <> bOldVisible
    If sglTransparency < 0 Then sglTransparency = 0     'an automatic line reads -2147483648

'---- Gives everything back
    oPrevious.Select
    If bHostWasHidden Then oHostShape.Visible = msoFalse
    mxParentMap.MapShapes.MapShapesEventsWatch.ResumeWatching False

    Exit Function

ErrH:
    lErrNumber = Err.Number: sErrSource = Err.Source: sErrDescription = Err.Description: lErrLine = Erl
    If bHostWasHidden Then oHostShape.Visible = msoFalse
    If bWatchSuspended Then mxParentMap.MapShapes.MapShapesEventsWatch.ResumeWatching False
    fmodErrors_RaiseError lErrNumber, sErrSource, "mxMapsDisplayUtils.PickColorAndTransparency", sErrDescription, lErrLine

End Function

'----------------------------------------------------------
'-- Purpose       : Splits a Long color into its R / G / B components.
'-- Prerequisites : none
'-- Invoked       : Me>PickNewColor
'-- Args          : iColor - the color to split
'                   iR     - [out] red component
'                   iG     - [out] green component
'                   iB     - [out] blue component
'----------------------------------------------------------
Private Sub ColorToRGB(ByVal iColor As Long, iR As Integer, iG As Integer, iB As Integer)
  
    iR = iColor Mod 256
    iColor = iColor \ 256
    iG = iColor Mod 256
    iColor = iColor \ 256
    iB = iColor Mod 256

End Sub

'----------------------------------------------------------
'-- Purpose       : Converts an OKLCH color to an RGB Long. OKLCH is perceptual : equal steps of
'                   L look equal whatever the hue, which HLS never did
'-- Prerequisites : none
'-- Invoked       : mxMapColoring>CalculateColorsForDivergingPalette,
'                   >CalculateColorsForQualitativePalette, >CalculateColorsForSequentialPalette ;
'                   mxUfCtrlEventsHFormatting2>SyncPaletteControls
'-- Args          : dblL   - perceived lightness, 0 (black) to 1 (white)
'                   dblC   - chroma, 0 (grey) upwards ; about 0.37 at most in sRGB
'                   dblHue - hue angle in degrees, any value (taken modulo 360)
'-- Returns       : the color as an RGB() Long (&H00BBGGRR)
'-- N.B           : a lightness and hue pair cannot carry every chroma in sRGB. Out of gamut, the
'                   chroma is lowered by bisection until it fits : the hue and the lightness are
'                   kept, which is what a ramp needs - a clipped channel would shift both.
'                   OKLab : Bjorn Ottosson, 2020 (the published matrices, implemented here).
'                   Pure VBA, Mac-portable
'----------------------------------------------------------
Public Function OklchToRGB( _
    ByVal dblL As Double, ByVal dblC As Double, ByVal dblHue As Double) As Long

    On Error GoTo ErrH:

Dim dblR    As Double, dblG As Double, dblB As Double
Dim dblLow  As Double, dblHigh As Double, dblMid As Double
Dim i       As Long

    If dblL < 0 Or dblL > 1 Or dblC < 0 Then _
        Err.Raise peERR_ERRHDL_CODENBR_UNEXPECTEDACTION, "mxMapsDisplayUtils.OklchToRGB", _
                  "OKLCH out of range : L = " & dblL & ", C = " & dblC

    OklchToLinearRGB dblL, dblC, dblHue, dblR, dblG, dblB
    If Not IsLinearRGBInGamut(dblR, dblG, dblB) Then
        dblHigh = dblC
        For i = 1 To ciGAMUT_BISECTIONS
            dblMid = (dblLow + dblHigh) / 2
            OklchToLinearRGB dblL, dblMid, dblHue, dblR, dblG, dblB
            If IsLinearRGBInGamut(dblR, dblG, dblB) Then dblLow = dblMid Else dblHigh = dblMid
        Next i
        OklchToLinearRGB dblL, dblLow, dblHue, dblR, dblG, dblB
    End If

    OklchToRGB = RGB(LinearToSrgb8(dblR), LinearToSrgb8(dblG), LinearToSrgb8(dblB))

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsDisplayUtils.OklchToRGB", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : The highest chroma a lightness and hue can carry while staying displayable in sRGB
'-- Prerequisites : none
'-- Invoked       : mxMapColoring>CalculateColorsForQualitativePalette
'-- Args          : dblL   - perceived lightness, 0..1
'                   dblHue - hue angle in degrees
'-- Returns       : the chroma, 0 for black and white
'-- N.B           : it varies a lot with the hue : at the same lightness, a red or a purple carries far
'                   more chroma than a yellow or a cyan. A palette asking each hue for a share of its own
'                   maximum is as vivid as each hue allows
'----------------------------------------------------------
Public Function MaxChroma(ByVal dblL As Double, ByVal dblHue As Double) As Double

    On Error GoTo ErrH:

Dim dblR    As Double, dblG As Double, dblB As Double
Dim dblLow  As Double, dblHigh As Double, dblMid As Double
Dim i       As Long

    If dblL < 0 Or dblL > 1 Then _
        Err.Raise peERR_ERRHDL_CODENBR_UNEXPECTEDACTION, "mxMapsDisplayUtils.MaxChroma", "OKLCH lightness out of 0..1 : " & dblL

    dblHigh = cdblCHROMA_SEARCH_MAX
    For i = 1 To ciGAMUT_BISECTIONS
        dblMid = (dblLow + dblHigh) / 2
        OklchToLinearRGB dblL, dblMid, dblHue, dblR, dblG, dblB
        If IsLinearRGBInGamut(dblR, dblG, dblB) Then dblLow = dblMid Else dblHigh = dblMid
    Next i
    MaxChroma = dblLow

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsDisplayUtils.MaxChroma", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : OKLCH to linear sRGB channels, unclipped : out of gamut, a channel leaves 0..1
'-- Prerequisites : none
'-- Invoked       : Me>MaxChroma, >OklchToRGB
'-- Args          : dblL, dblC, dblHue - the OKLCH color (see Me>OklchToRGB)
'                   dblR, dblG, dblB   - [out] the linear sRGB channels
'----------------------------------------------------------
Private Sub OklchToLinearRGB( _
    ByVal dblL As Double, ByVal dblC As Double, ByVal dblHue As Double, _
    ByRef dblR As Double, ByRef dblG As Double, ByRef dblB As Double)

Dim dblA        As Double, dblBb As Double
Dim dblLong     As Double, dblMedium As Double, dblShort As Double

'---- polar to OKLab
    dblA = dblC * Cos(dblHue * cdblPI / 180)
    dblBb = dblC * Sin(dblHue * cdblPI / 180)

'---- OKLab to the cone responses, cubed
    dblLong = dblL + 0.3963377774 * dblA + 0.2158037573 * dblBb
    dblMedium = dblL - 0.1055613458 * dblA - 0.0638541728 * dblBb
    dblShort = dblL - 0.0894841775 * dblA - 1.291485548 * dblBb
    dblLong = dblLong * dblLong * dblLong
    dblMedium = dblMedium * dblMedium * dblMedium
    dblShort = dblShort * dblShort * dblShort

'---- cone responses to linear sRGB
    dblR = 4.0767416621 * dblLong - 3.3077115913 * dblMedium + 0.2309699292 * dblShort
    dblG = -1.2684380046 * dblLong + 2.6097574011 * dblMedium - 0.3413193965 * dblShort
    dblB = -0.0041960863 * dblLong - 0.7034186147 * dblMedium + 1.707614701 * dblShort

End Sub

'----------------------------------------------------------
'-- Purpose       : True when three linear sRGB channels are all in 0..1, within a rounding tolerance
'-- Prerequisites : none
'-- Invoked       : Me>MaxChroma, >OklchToRGB
'-- Args          : dblR, dblG, dblB - linear sRGB channels
'-- Returns       : True when the color is displayable as such
'----------------------------------------------------------
Private Function IsLinearRGBInGamut(ByVal dblR As Double, ByVal dblG As Double, ByVal dblB As Double) As Boolean

    IsLinearRGBInGamut = dblR >= -cdblGAMUT_TOLERANCE And dblR <= 1 + cdblGAMUT_TOLERANCE _
                     And dblG >= -cdblGAMUT_TOLERANCE And dblG <= 1 + cdblGAMUT_TOLERANCE _
                     And dblB >= -cdblGAMUT_TOLERANCE And dblB <= 1 + cdblGAMUT_TOLERANCE

End Function

'----------------------------------------------------------
'-- Purpose       : A linear sRGB channel to its 8-bit value : clamped, then gamma-encoded
'-- Prerequisites : none
'-- Invoked       : Me>OklchToRGB
'-- Args          : dblValue - a linear channel, about 0..1
'-- Returns       : 0..255
'----------------------------------------------------------
Private Function LinearToSrgb8(ByVal dblValue As Double) As Long

Dim dblEncoded As Double

    If dblValue < 0 Then dblValue = 0
    If dblValue > 1 Then dblValue = 1
    If dblValue <= 0.0031308 Then
        dblEncoded = 12.92 * dblValue
    Else
        dblEncoded = 1.055 * dblValue ^ (1 / 2.4) - 0.055
    End If
    LinearToSrgb8 = Int(dblEncoded * 255 + 0.5)

End Function




