VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "mxMapsChartTypes"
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
' Class name    :   mxMapsChartTypes
' Hierarchy     :   ThisWorkbook > mxMaps > mxMapsChartTypes
' Purpose       :   Single source of truth for the Excel chart types the project supports
' Depends on    :   mxMaps, gpcDictionary
'
'------------------------------------------------------------------------------


'--------------------------------------
' Properties
'--------------------------------------
' DefaultBuiltinTypeForDShapeLabel      Long                                Read-Only   : built-in shape type used for autonomous labels
' BuiltInShapeTypeForSectorsColor       Integer                             Read-Only   : pseudo built-in type marking sector-color legends
'--------------------------------------

'--------------------------------------
' Methods
'--------------------------------------
' Public  IsSupported                   (ByVal exlChtType As XlChartType) As Boolean    : True if chart type is supported
' Public  GetDataShapeTypeCategory      (ByVal exlChtType As XlChartType) _
'                                                              As peOBJ_MTYPES_DSHPTYPS : chart type -> data category
' Public  GetLegendType                 (ByVal exlChtType As XlChartType) _
'                                                              As peOBJ_MTYPES_LGDTYPES : chart type -> legend treatment
' Public  GetLabelKey                   (ByVal exlChtType As XlChartType) As String     : chart type -> i18n label key
' Public  GetDefaultChartStyle          (ByVal exlChtType As XlChartType) As Long       : chart type -> Excel's default ChartStyle
' Public  GetSupportedChartTypes        () As gpcDictionary                             : dictionary of supported chart typess
' Public  GetChartTypesLabelsArray      () As Variant()                                 : flat [label, value] array for the UI
'--------------------------------------

Option Explicit

'----- Class instance variables
Private ciSupportedChartTypes           As gpcDictionary

'----- Class constants
'- Descriptor column indexes
Private Const ciIDX_CATEGORY            As Integer = 0  ' peOBJ_MTYPES_DSHPTYPS
Private Const ciIDX_IS3D                As Integer = 1  ' Boolean
Private Const ciIDX_LEGENDTYPE          As Integer = 2  ' peOBJ_MTYPES_LGDTYPES (treatment)
Private Const ciIDX_LABELKEY            As Integer = 3  ' i18n key (String)
Private Const ciIDX_DEFAULTSTYLE        As Integer = 4  ' Long : the ChartStyle AddChart2 gives a new chart of the type

'----- The ChartStyle AddChart2 (style -1) gives a new chart of each family : Excel has no enum for them,
'      Chart.ChartStyle is a bare number
Private Const clDEFAULTSTYLE_BUBBLE     As Long = 269   'xlBubble ; xlBubble3DEffect too : AddChart2 draws it as a 2D one
Private Const clDEFAULTSTYLE_COLUMN     As Long = 201   'xlColumnClustered
Private Const clDEFAULTSTYLE_3DCOLUMN   As Long = 286   'xl3DColumnClustered
Private Const clDEFAULTSTYLE_PIE        As Long = 251   'xlPie, xlDoughnut
Private Const clDEFAULTSTYLE_3DPIE      As Long = 262   'xl3DPie

Private Const clDEFAULTBUILTINTYPEFORDSHAPELABEL    As Long = MsoAutoShapeType.msoShapeRoundedRectangularCallout 'N.B:constant
Private Const ciSECTORCOLORPSEUDOBUILTINTYPE        As Integer = 31416 'N.B:constant


'----------------------------------------------------------
' Properties
'----------------------------------------------------------

''''''''''''''
' DefaultBuiltinTypeForDShapeLabel
''''''''''''''
Public Property Get DefaultBuiltinTypeForDShapeLabel() As Long
    DefaultBuiltinTypeForDShapeLabel = clDEFAULTBUILTINTYPEFORDSHAPELABEL
End Property

''''''''''''''
' BuiltInShapeTypeForSectorsColor
''''''''''''''
Public Property Get BuiltInShapeTypeForSectorsColor() As Integer
    BuiltInShapeTypeForSectorsColor = ciSECTORCOLORPSEUDOBUILTINTYPE
End Property


'----------------------------------------------------------
' Methods
'----------------------------------------------------------

'----------------------------------------------------------
'-- Purpose       : True when the chart type format is supported
'-- Prerequisites : none
'-- Invoked       : Me>GetDataShapeTypeCategory, >GetLabelKey, >GetLegendType ;
'                   mmodCustomMenus>RCbCustomizedChangeChartType ;
'                   mmodCustomRibbon>RCbMyChartChangeTypeButtonOnAction
'-- Args          : exlChtType = the chart type to probe
'-- Returns       : Boolean
'----------------------------------------------------------
Public Function IsSupported(ByVal exlChtType As XlChartType) As Boolean

    On Error GoTo ErrH:

    IsSupported = GetSupportedChartTypes.Exists(exlChtType)

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsChartTypes.IsSupported", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Gets DataShapeType code for chart type
'-- Prerequisites : none
'-- Invoked       : mxDataShapeTypes>GetDShapeTypeFromXlChartType
'-- Args          : exlChtType - Excel chart type
'-- Returns       : the DataShapeType code peOBJ_MTYPES_DSHPTYPS (...TYPENOTSUPPORTED if unknown)
'----------------------------------------------------------
Public Function GetDataShapeTypeCategory(ByVal exlChtType As XlChartType) As peOBJ_MTYPES_DSHPTYPS
    
    On Error GoTo ErrH:
    
    If IsSupported(CLng(exlChtType)) Then
        GetDataShapeTypeCategory = GetSupportedChartTypes(CLng(exlChtType))(ciIDX_CATEGORY)
    Else
        GetDataShapeTypeCategory = peOBJ_MTYPES_DSHPTYP_TYPENOTSUPPORTED
    End If
    
    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsChartTypes.GetDataShapeTypeCategory", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Gets LegendShape type code for chart type
'-- Prerequisites : none
'-- Invoked       : mxLegendShapes>LegendTypeFromBuiltInShapeType
'-- Args          : exlChtType - Excel chart type
'-- Returns       : the legend type code peOBJ_MTYPES_LGDTYPES
'----------------------------------------------------------
Public Function GetLegendType(ByVal exlChtType As XlChartType) As peOBJ_MTYPES_LGDTYPES
    
    On Error GoTo ErrH:
    
    If IsSupported(CLng(exlChtType)) Then GetLegendType = GetSupportedChartTypes(CLng(exlChtType))(ciIDX_LEGENDTYPE)

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsChartTypes.GetLegendType", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Gets i18n label key for chart type
'-- Prerequisites : none
'-- Invoked       : Me>GetChartTypesLabelsArray
'-- Args          : exlChtType - Excel chart type
'-- Returns       : the i18n key (string) for the chart type label
'----------------------------------------------------------
Public Function GetLabelKey(ByVal exlChtType As XlChartType) As String
    
    On Error GoTo ErrH:
    
    If IsSupported(CLng(exlChtType)) Then GetLabelKey = GetSupportedChartTypes(CLng(exlChtType))(ciIDX_LABELKEY)
    
    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsChartTypes.GetLabelKey", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Gets the chart style Excel gives a new chart of the type (AddChart2, style -1)
'-- Prerequisites : none
'-- Invoked       : mxDataShapes>ModifyDataShapesChartType
'-- Args          : exlChtType - Excel chart type
'-- Returns       : the ChartStyle number
'-- N.B           : a chart keeps its style through a type change : a circle chart turned pie would keep
'                   the 25 % transparent fills of the bubbles. A type not supported raises : no style is a
'                   silent default
'----------------------------------------------------------
Public Function GetDefaultChartStyle(ByVal exlChtType As XlChartType) As Long

    On Error GoTo ErrH:

    If Not IsSupported(CLng(exlChtType)) Then _
        Err.Raise peERR_ERRHDL_CODENBR_UNEXPECTEDACTION, "mxMapsChartTypes.GetDefaultChartStyle", _
                  "Chart type not supported : " & exlChtType
    GetDefaultChartStyle = GetSupportedChartTypes(CLng(exlChtType))(ciIDX_DEFAULTSTYLE)

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsChartTypes.GetDefaultChartStyle", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Gets a dictionary of supported chart types
'-- Prerequisites : none
'-- Invoked       : Me>GetChartTypesLabelsArray, >GetDataShapeTypeCategory, >GetLabelKey,
'                   >GetLegendType, >IsSupported
'-- Returns       : the descriptor dictionary (XlChartType -> Array(category, 3D, legend, labelKey))
'-- Args          : none
'----------------------------------------------------------
Public Function GetSupportedChartTypes() As gpcDictionary

    On Error GoTo ErrH:

    Set GetSupportedChartTypes = ciSupportedChartTypes

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsChartTypes.GetSupportedChartTypes", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Builds a flat array for the chart type chooser UI:
'                   the autonomous-label pseudo-chart-type first, then one (localized label, XlChartType) pair per supported chart type.
'-- Prerequisites : none
'-- Invoked       : mxDataShapes>ModifyDataShapesChartType ; mxUfCtrlEventsHDataChoice>DatActv
'-- Returns       : the descriptor dictionary (XlChartType -> Array(category, 3D, legend, labelKey, default style))
'----------------------------------------------------------
Public Function GetChartTypesLabelsArray() As Variant()

    On Error GoTo ErrH:

Dim avKeys      As Variant
Dim avTmp()     As Variant
Dim lCount      As Long
Dim i           As Long
Dim n           As Long

    With ThisWorkbook.Maps

    avKeys = GetSupportedChartTypes.Keys            ' list of supported chart types
    lCount = UBound(avKeys) - LBound(avKeys) + 1    ' number of supported chart types

    '-- flat array [label, value, ...] : autonomous-label pseudo-type first (not a chart type),
    '   then one (label, XlChartType) pair per supported chart type
    ReDim avTmp(0 To (1 + lCount) * 2 - 1)

    avTmp(0) = .MapsLocalizer.GetText("UFM_UFDCHOIC_CTL_VLUE_AUTONOMOUSLABEL")
    avTmp(1) = DefaultBuiltinTypeForDShapeLabel
    n = 2
    For i = LBound(avKeys) To UBound(avKeys)
        avTmp(n) = .MapsLocalizer.GetText(.MapsChartTypes.GetLabelKey(avKeys(i)))
        avTmp(n + 1) = avKeys(i)
        n = n + 2
    Next i
    
    End With

    GetChartTypesLabelsArray = avTmp

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsChartTypes.GetChartTypesLabelsArray", Err.Description, Erl

End Function


'----------------------------------------------------------
' Events (Class)
'----------------------------------------------------------

Private Sub Class_Initialize()


'---- Initializes GetSupportedChartTypes dictionary

    Set ciSupportedChartTypes = New gpcDictionary

    'XlChartType category, 3D, legend treatment, i18n label key, default chart style

    ciSupportedChartTypes.Add xlBubble, _
            Array(peOBJ_MTYPES_DSHPTYP_CCLCHART, False, peOBJ_MTYPES_LGDTYPE_GRADUATED, "UFM_UFDCHOIC_CTL_VLUE_CHARTTYPECIRCLES", clDEFAULTSTYLE_BUBBLE)

    ciSupportedChartTypes.Add xlBubble3DEffect, _
            Array(peOBJ_MTYPES_DSHPTYP_CCLCHART, True, peOBJ_MTYPES_LGDTYPE_GRADUATED, "UFM_UFDCHOIC_CTL_VLUE_CHARTTYPE3DCIRCLES", clDEFAULTSTYLE_BUBBLE)

    ciSupportedChartTypes.Add xlColumnClustered, _
            Array(peOBJ_MTYPES_DSHPTYP_BARCHART, False, peOBJ_MTYPES_LGDTYPE_GRADUATED, "UFM_UFDCHOIC_CTL_VLUE_CHARTTYPECOLUMNS", clDEFAULTSTYLE_COLUMN)

    ciSupportedChartTypes.Add xl3DColumnClustered, _
            Array(peOBJ_MTYPES_DSHPTYP_BARCHART, True, peOBJ_MTYPES_LGDTYPE_GRADUATED, "UFM_UFDCHOIC_CTL_VLUE_CHARTTYPE3DCOLUMNS", clDEFAULTSTYLE_3DCOLUMN)

    ciSupportedChartTypes.Add xlPie, _
            Array(peOBJ_MTYPES_DSHPTYP_PIECHART, False, peOBJ_MTYPES_LGDTYPE_COMPOSITION, "UFM_UFDCHOIC_CTL_VLUE_CHARTTYPEPIES", clDEFAULTSTYLE_PIE)

    ciSupportedChartTypes.Add xl3DPie, _
            Array(peOBJ_MTYPES_DSHPTYP_PIECHART, True, peOBJ_MTYPES_LGDTYPE_COMPOSITION, "UFM_UFDCHOIC_CTL_VLUE_CHARTTYPE3DPIES", clDEFAULTSTYLE_3DPIE)

    ciSupportedChartTypes.Add xlDoughnut, _
            Array(peOBJ_MTYPES_DSHPTYP_PIECHART, False, peOBJ_MTYPES_LGDTYPE_COMPOSITION, "UFM_UFDCHOIC_CTL_VLUE_CHARTTYPEDOUGHNUT", clDEFAULTSTYLE_PIE)

End Sub


