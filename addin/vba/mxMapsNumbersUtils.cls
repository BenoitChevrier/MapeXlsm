VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "mxMapsNumbersUtils"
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
' Class name    : mxMapsNumbersUtils
' Hierarchy     : ThisWorkbook > mxMaps > mxMapsNumbersUtils
' Purpose       : Number formats helpers : decimal separator normalization, decimal
'                 digits count, percent suffix handling
' Depends on    : mxMapsLocalizer
'
'------------------------------------------------------------------------------


'--------------------------------------
' Methods
'--------------------------------------
'=== Separators and formats read from the OS locale ===
' Public  IsNotDefined                  (ByVal sValue As String) As Boolean             : True on the localized "not defined" marker
' Public  SetDecimalSeparatorToDot      (ByVal vNumber As Variant) As Variant           : normalizes the decimal separator to "."
' Public  SetDecimalSeparatorToComma    (ByVal vNumber As Variant) As Variant           : normalizes the decimal separator to ","
' Public  SetNumberFormatPercent        (ByVal sNumberFormat As String, _
'                                        ByVal bFormatInPercent As Boolean) As String   : adds or strips the percent suffix
' Public  HasTextPercentFormat          (ByVal sText As String)                         : True when the text carries a percent sign
'
'=== Calculation methods
' Public  ValuesSum                     (ByRef avValues() As Variant) As Double         : the sum of a vector of numbers
' Public  ValuesMedian                  (ByRef avValues() As Variant) As Double         : the median of a vector of numbers
' Public  ValuesMinimum                 (ByRef avValues() As Variant) As Double         : the smallest of a vector of numbers
' Public  ValuesMaximum                 (ByRef avValues() As Variant) As Double         : the greatest of a vector of numbers
' Public  ValuesWeightedAverage         (ByRef avValues() As Variant, _
'                                        ByRef avWeights() As Variant) As Variant       : the weighted average ; Empty when the weights sum to 0
'=== Formats read from the map language, independent of the OS locale ===
' Private LanguageSeparators            (ByVal sLanguage As String, _
'                                        ByRef sDecimal As String, _
'                                        ByRef sThousands As String)                    : the separators a map language requires
' Public  FormatValue                   (ByVal dblValue As Double, _
'                                        ByVal iDigits As Integer, _
'                                        ByVal bPercent As Boolean, _
'                                        ByVal sLanguage As String) As String           : formats a value in a map language convention
' Public  NiceFloor                     (ByVal d As Double) As Double                   : the largest one-digit value at or under a value
'--------------------------------------

Option Explicit


'----------------------------------------------------------
' Methods
'----------------------------------------------------------


'--------------------------
' Separators and formats read from the OS locale
'--------------------------

'----------------------------------------------------------
'-- Purpose       : True when the text equals the localized "not defined" data marker
'-- Prerequisites : the localizer is loaded (ThisWorkbook.Maps>MapsLocalizer)
'-- Invoked       : mxDataChart>SeriesLiteralValue ; mxMapShapeText>InitText ; mxSectorShape>SetText
'-- Args          : sValue = the cell text to test
'-- Returns       : Boolean
'----------------------------------------------------------
Public Function IsNotDefined(ByVal sValue As String) As Boolean

    On Error GoTo ErrH:

    IsNotDefined = (sValue = ThisWorkbook.Maps.MapsLocalizer.GetText("WKS_DTASHEET_CLL_VLUE_NOTDEFINED"))

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsNumbersUtils.IsNotDefined", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Normalizes a number-like value to the dot decimal separator (locale-safe
'                   string round-trips : series formulas, saved control values)
'-- Prerequisites : none
'-- Invoked       : mxDataChart>AddSeriesToModifiedChart, >AddSeriesToNewChart,
'                   >ModifySeriesFormula, >RefreshSeriesDataLabelsCaption ; mxLegendShape>NumToDot ;
'                   mxMapShapeText>InitText ; mxUForm>SaveControlProperties
'-- Args          : vNumber = the value to normalize
'-- Returns       : the normalized value (Variant)
'----------------------------------------------------------
Public Function SetDecimalSeparatorToDot(ByVal vNumber As Variant) As Variant

    On Error GoTo ErrH:

Dim sDgtSep As String

    If IsNumeric(vNumber) Then
        sDgtSep = Application.DecimalSeparator
        If sDgtSep = "," Then
            SetDecimalSeparatorToDot = Replace(vNumber, sDgtSep, ".")
        Else
            SetDecimalSeparatorToDot = vNumber
        End If
    Else
        SetDecimalSeparatorToDot = Replace(vNumber, ",", ".")
    End If

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsNumbersUtils.SetDecimalSeparatorToDot", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Normalizes a number-like value to the comma decimal separator (mirror
'                   of SetDecimalSeparatorToDot)
'-- Prerequisites : none
'-- Invoked       : mxUForm>ReloadControlProperties
'-- Args          : vNumber = the value to normalize
'-- Returns       : the normalized value (Variant)
'----------------------------------------------------------
Public Function SetDecimalSeparatorToComma(ByVal vNumber As Variant) As Variant

    On Error GoTo ErrH:

Dim sDgtSep As String

    If IsNumeric(vNumber) Then
        sDgtSep = Application.DecimalSeparator
        If sDgtSep = "." Then
            SetDecimalSeparatorToComma = Replace(vNumber, sDgtSep, ",")
        Else
            SetDecimalSeparatorToComma = vNumber
        End If
    Else
        SetDecimalSeparatorToComma = Replace(vNumber, ".", ",")
    End If

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsNumbersUtils.SetDecimalSeparatorToComma", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Adds or strips the percent suffix of a display number format
'-- Prerequisites : none
'-- Invoked       : mxDataSeriesLabel>NumberFormatInPercent ; mxDataShapes>CarryDataLabelRow
'-- Args          : sNumberFormat = the format ; bFormatInPercent = True adds, False strips
'-- Returns       : the adjusted format
'----------------------------------------------------------
Public Function SetNumberFormatPercent(ByVal sNumberFormat As String, ByVal bFormatInPercent As Boolean) As String

    On Error GoTo ErrH:

    If bFormatInPercent Then
        If Not HasTextPercentFormat(sNumberFormat) Then sNumberFormat = sNumberFormat & " %"
    Else
        sNumberFormat = Replace(Replace(sNumberFormat, " %", "%"), "%", vbNullString)
    End If
    
    SetNumberFormatPercent = sNumberFormat

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsNumbersUtils.SetNumberFormatPercent", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : True when the text carries a percent sign
'-- Prerequisites : none
'-- Invoked       : Me>GetDigitsCountFromText, >SetNumberFormatPercent ;
'                   mxMapShapeText>InitNumberFormatFromText
'-- Args          : sText = the text to probe
'-- Returns       : Boolean (Variant-typed)
'----------------------------------------------------------
Public Function HasTextPercentFormat(ByVal sText As String) As Variant

    On Error GoTo ErrH:

Dim iPos As Integer

    iPos = InStr(1, sText, "%")
    If iPos <> 0 Then HasTextPercentFormat = True Else HasTextPercentFormat = False

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsNumbersUtils.HasTextPercentFormat", Err.Description, Erl

End Function


'--------------------------
' Calculation methods
'--------------------------

'----------------------------------------------------------
'-- Purpose       : The sum of a vector of numbers
'-- Prerequisites : avValues holds at least one number
'-- Invoked       : mxSectorsGroup>CalculateValue
'-- Args          : avValues - the numbers
'----------------------------------------------------------
Public Function ValuesSum(ByRef avValues() As Variant) As Double

    On Error GoTo ErrH:

Dim i   As Long

    For i = LBound(avValues) To UBound(avValues)
        ValuesSum = ValuesSum + avValues(i)
    Next i

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsNumbersUtils.ValuesSum", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : The median of a vector of numbers : the middle value, or the mean of the two middle
'                   values when the count is even
'-- Prerequisites : avValues holds at least one number
'-- Invoked       : mxSectorsGroup>CalculateValue
'-- Args          : avValues - the numbers, left unsorted
'-- N.B           : a copy is sorted (fmodArraysFunctions>Sort, a quicksort : a group may hold hundreds
'                   of sectors)
'----------------------------------------------------------
Public Function ValuesMedian(ByRef avValues() As Variant) As Double

    On Error GoTo ErrH:

Dim avSorted()  As Variant
Dim lFirst      As Long
Dim lCount      As Long

    avSorted = avValues
    lFirst = LBound(avSorted)
    lCount = UBound(avSorted) - lFirst + 1
    If lCount > 1 Then fmodArraysFunctions.Sort avSorted, lFirst, UBound(avSorted)

    If lCount Mod 2 = 1 Then
        ValuesMedian = avSorted(lFirst + lCount \ 2)
    Else
        ValuesMedian = (avSorted(lFirst + lCount \ 2 - 1) + avSorted(lFirst + lCount \ 2)) / 2
    End If

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsNumbersUtils.ValuesMedian", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : The smallest of a vector of numbers
'-- Prerequisites : avValues holds at least one number
'-- Invoked       : mxSectorsGroup>CalculateValue
'-- Args          : avValues - the numbers
'----------------------------------------------------------
Public Function ValuesMinimum(ByRef avValues() As Variant) As Double

    On Error GoTo ErrH:

Dim i   As Long

    ValuesMinimum = avValues(LBound(avValues))
    For i = LBound(avValues) + 1 To UBound(avValues)
        If avValues(i) < ValuesMinimum Then ValuesMinimum = avValues(i)
    Next i

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsNumbersUtils.ValuesMinimum", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : The greatest of a vector of numbers
'-- Prerequisites : avValues holds at least one number
'-- Invoked       : mxSectorsGroup>CalculateValue
'-- Args          : avValues - the numbers
'----------------------------------------------------------
Public Function ValuesMaximum(ByRef avValues() As Variant) As Double

    On Error GoTo ErrH:

Dim i   As Long

    ValuesMaximum = avValues(LBound(avValues))
    For i = LBound(avValues) + 1 To UBound(avValues)
        If avValues(i) > ValuesMaximum Then ValuesMaximum = avValues(i)
    Next i

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsNumbersUtils.ValuesMaximum", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : The weighted average of a vector of numbers : sum of value x weight over sum of weights
'-- Prerequisites : avValues and avWeights hold the same count, at least one
'-- Invoked       : mxSectorsGroup>CalculateValue
'-- Args          : avValues  - the numbers
'                   avWeights - their weights, same bounds
'-- Returns       : the average ; Empty when the weights sum to 0, where it has no value
'----------------------------------------------------------
Public Function ValuesWeightedAverage(ByRef avValues() As Variant, ByRef avWeights() As Variant) As Variant

    On Error GoTo ErrH:

Dim dblProducts As Double
Dim dblWeights  As Double
Dim i           As Long

    For i = LBound(avValues) To UBound(avValues)
        dblProducts = dblProducts + avValues(i) * avWeights(i)
        dblWeights = dblWeights + avWeights(i)
    Next i
    If dblWeights <> 0 Then ValuesWeightedAverage = dblProducts / dblWeights

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsNumbersUtils.ValuesWeightedAverage", Err.Description, Erl

End Function


'--------------------------
' Map-language formatting
'--------------------------

'----------------------------------------------------------
'-- Purpose       : Decimal / thousands separators for a map language, independent of the
'                   OS locale (a map must render the same everywhere). Keyed on the LCID's
'                   primary language, so regional variants collapse into the right case
'-- Prerequisites : none
'-- Invoked       : Me>FormatValue
'-- Args          : sLanguage  - the map language LCID (e.g. "1036")
'                   sDecimal   - [out] the decimal separator that language uses
'                   sThousands - [out] the thousands separator that language uses
'----------------------------------------------------------
Private Sub LanguageSeparators( _
    ByVal sLanguage As String, _
    ByRef sDecimal As String, _
    ByRef sThousands As String)
                               
    '-- A non-numeric code (the reserved "source's own language") carries no number convention :
    '   Val() would return 0 and fall into Case Else.
    '   The interface language as default is the sensible stand-in.
    If Not IsNumeric(sLanguage) Then sLanguage = ThisWorkbook.Maps.MapsLocalizer.Language
    Select Case (Val(sLanguage) And &H3FF&)                  'primary language id
        Case &H9&:  sDecimal = ".": sThousands = ","         'English  (US / UK / ...)
        Case &HC&:  sDecimal = ",": sThousands = Chr$(160)   'French   (FR / CA / BE / ...) ; Chr$(160)=nbsp, linter-safe
        Case Else:  sDecimal = ",": sThousands = "."         'Spanish / German / Portuguese / Italian / ...
    End Select
    
End Sub

'----------------------------------------------------------
'-- Purpose       : Formats a number as a string in the map language convention (thousands
'                   grouping + decimal + optional percent), independent of the OS locale
'-- Prerequisites : none
'-- Invoked       : mxDataChart>ComposeDataLabelCaption ; mxLegendShapes>FormatBound ;
'                   mxMapShapeText>SetNumberFormat, >SetValueText
'-- Args          : dblValue - the value ; iDigits - decimals ; bPercent - True => x100 & " %" ;
'                   sLanguage - map language LCID
'-- Returns       : the formatted string
'----------------------------------------------------------
Public Function FormatValue( _
    ByVal dblValue As Double, ByVal iDigits As Integer, _
    ByVal bPercent As Boolean, ByVal sLanguage As String) As String

    On Error GoTo ErrH:

Dim sDec As String, sThou As String
Dim dblV As Double, dblScaled As Double
Dim sDigits As String, sInt As String, sFrac As String
Dim sSign As String, sOut As String
Dim i As Long, lLen As Long

    LanguageSeparators sLanguage, sDec, sThou

    dblV = dblValue
    If bPercent Then dblV = dblV * 100

'---- Scale to an integer carrying iDigits decimals -> a pure digit string (no locale involved)
    dblScaled = Application.WorksheetFunction.Round(dblV * (10 ^ iDigits), 0)
    If dblScaled < 0 Then sSign = "-": dblScaled = -dblScaled
    sDigits = Format$(dblScaled, "0")
    If Len(sDigits) < iDigits + 1 Then sDigits = String$(iDigits + 1 - Len(sDigits), "0") & sDigits

    sInt = Left$(sDigits, Len(sDigits) - iDigits)
    sFrac = Right$(sDigits, iDigits)

'---- Group the integer part in threes with the language thousands separator
    lLen = Len(sInt)
    For i = 1 To lLen
        If i > 1 And ((lLen - i + 1) Mod 3 = 0) Then sOut = sOut & sThou
        sOut = sOut & Mid$(sInt, i, 1)
    Next

    FormatValue = sSign & sOut _
                & IIf(iDigits > 0, sDec & sFrac, vbNullString) _
                & IIf(bPercent, " %", vbNullString)

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsNumbersUtils.FormatValue", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : The largest "round" value at or under a value : its first digit, then zeros (847 : 800)
'-- Prerequisites : none
'-- Invoked       : mxLegendShapes>NiceSamples
'-- Args          : d - the value
'-- Returns       : the round value ; 0 when d is not positive
'-- N.B           : the mantissa is rounded to 9 digits before it is compared, so a value that is round
'                   (1 000) is not taken one step down by a floating-point residue of the logarithm
'----------------------------------------------------------
Public Function NiceFloor(ByVal d As Double) As Double

    On Error GoTo ErrH:

Dim dblMag      As Double
Dim dblMantissa As Double

    If d <= 0 Then Exit Function

    dblMag = 10 ^ Int(Log(d) / Log(10#))
    dblMantissa = Round(d / dblMag, 9)
    If dblMantissa >= 10 Then dblMag = dblMag * 10: dblMantissa = Round(d / dblMag, 9)
    If dblMantissa < 1 Then dblMag = dblMag / 10: dblMantissa = Round(d / dblMag, 9)

    NiceFloor = Int(dblMantissa) * dblMag
    
    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsNumbersUtils.NiceFloor", Err.Description, Erl

End Function

