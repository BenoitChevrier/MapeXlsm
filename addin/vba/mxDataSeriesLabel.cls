VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "mxDataSeriesLabel"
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
' Class name    : mxDataSeriesLabel
' Hierarchy     : ThisWorkbook > mxMaps > mxMap > mxDataShapes > mxDataShape > mxDataChart > mxDataSeriesLabels > mxDataSeriesLabel
' Purpose       : Wrapper for one chart DataLabel (its text, formatting and content flags)
' Depends on    : mxDataSeriesLabels, mxMap, mxMapIDsHandler, gpcTable
'
'------------------------------------------------------------------------------


'--------------------------------------
' Properties
'--------------------------------------
' Parent                                mxDataSeriesLabels                  Read-Write  : write-once ; parent collection
' ParentMap                             mxMap                               Read-Write  : also wires MapIDsHandler
' MapIDsHandler                         mxMapIDsHandler                     Read-Only   : set through ParentMap
' InstanceUID                           String                              Read-Write  : unique ID
' BuiltInObject                         DataLabel                           Read-Write  : the underlying Excel DataLabel
' Visible                               Boolean                             Read-Write  : is the label visible
' FontSize                              Long                                Read-Write  : font size
' FontColor                             Long                                Read-Write  : font color
' LineVisible                           Boolean                             Read-Write  : wraps the label line visibility
' LineColor                             Long                                Read-Write  : wraps the label line color
' LineTransparency                      Single                              Read-Write  : wraps the label line transparency
' FillVisible                           Boolean                             Read-Write  : wraps the label fill visibility
' FillColor                             Long                                Read-Write  : wraps the label fill color
' FillTransparency                      Single                              Read-Write  : wraps the label fill transparency
' WordWrap                              Boolean                             Read-Write  : wraps the label word-wrap
' AutoText                              Boolean                             Read-Write  : wraps the label auto-text flag
' Separator                             String                              Read-Write  : wraps the label separator
' NumberFormat                          String                              Read-Write  : wraps the label number format
' DigitsCount                           Integer                             Read-Write  : digits count
' ShowSeriesName                        Boolean                             Read-Write  : wraps DataLabel.ShowSeriesName
' ShowCategoryName                      Boolean                             Read-Write  : wraps DataLabel.ShowCategoryName
' ShowValue                             Boolean                             Read-Write  : wraps DataLabel.ShowValue
' ShowValueX                            Boolean                             Read-Write  : wraps the X value display
' ShowValueY                            Boolean                             Read-Write  : wraps the Y value display
' ShowBubbleSize                        Boolean                             Read-Write  : wraps DataLabel.ShowBubbleSize
' ShowPercentage                        Boolean                             Read-Write  : wraps DataLabel.ShowPercentage
' NumberFormatInPercent                 Boolean                             Read-Write  : is the number format a percentage
' ShowLegendKey                         Boolean                             Read-Write  : wraps DataLabel.ShowLegendKey
' Position                              XlDataLabelPosition                 Read-Write  : label position
'--------------------------------------

'--------------------------------------
' Methods
'--------------------------------------
' Public  DefaultLabelFormatting        ()                                              : applies the default label formatting
' Public  ReloadDLabelTextAndFormatting ()                                              : restores label text and formatting from the backup
' Public  ReloadFormatting              (ByVal eCategories As _
'                                       peFCT_UFRLDA_CATGRIES_OPTIONS)                  : re-applies requested categories on undo
' Public  ApplyPreviousLabelFormatting  ()                                              : pushes the stored formatting onto the built-in label
' Private StoreProperty                 (ByVal lListIndex As peTBL_LSKEYS_MSHPATTS, _
'                                       ByVal vValue As Variant)                        : mirrors a property into the attributes table
'--------------------------------------

Option Explicit

' Class properties variables
Private cpParent                        As mxDataSeriesLabels
Private cpParentMap                     As mxMap
Private cpMapIDsHandler                 As mxMapIDsHandler
Private cpInstanceUID                   As String
Private cpBuiltInObject                 As DataLabel
Private cpVisible                       As Boolean
Private cpFontSize                      As Long
Private cpFontColor                     As Long
Private cpLineVisible                   As Boolean
Private cpLineColor                     As Long
Private cpLineTransparency              As Single
Private cpFillVisible                   As Boolean
Private cpFillColor                     As Long
Private cpFillTransparency              As Single
Private cpWordWrap                      As Boolean
Private cpAutoText                      As Boolean
Private cpSeparator                     As String
Private cpNumberFormat                  As String
Private cpDigitsCount                   As Integer
Private cpShowSeriesName                As Boolean
Private cpShowCategoryName              As Boolean
Private cpShowValue                     As Boolean
Private cpShowValueX                    As Boolean
Private cpShowValueY                    As Boolean
Private cpShowBubbleSize                As Boolean
Private cpShowPercentage                As Boolean
Private cpNumberFormatInPercent         As Boolean
Private cpShowLegendKey                 As Boolean
Private cpPosition                      As XlDataLabelPosition


'----------------------------------------------------------
' Properties
'----------------------------------------------------------

''''''''''''''
' Parent
''''''''''''''
Public Property Set Parent(mxParent As mxDataSeriesLabels)
    If (cpParent Is Nothing) Or (mxParent Is Nothing) Then Set cpParent = mxParent
End Property

Public Property Get Parent() As mxDataSeriesLabels
    Set Parent = cpParent
End Property

''''''''''''''
' ParentMap
''''''''''''''
Public Property Set ParentMap(ByVal mxParentMap As mxMap)
    Set cpParentMap = mxParentMap
    If mxParentMap Is Nothing Then
        Set MapIDsHandler = Nothing
    Else
        Set MapIDsHandler = mxParentMap.MapIDsHandler
    End If
End Property

Public Property Get ParentMap() As mxMap
    Set ParentMap = cpParentMap
End Property

''''''''''''''
' MapIDsHandler
''''''''''''''
Private Property Set MapIDsHandler(ByVal mxMapIDsHandler As mxMapIDsHandler)
    Set cpMapIDsHandler = mxMapIDsHandler
End Property

Public Property Get MapIDsHandler() As mxMapIDsHandler
    Set MapIDsHandler = cpMapIDsHandler
End Property

''''''''''''''
' InstanceUID
''''''''''''''
Public Property Let InstanceUID(sInstanceUID As String)
      cpInstanceUID = sInstanceUID
End Property

Public Property Get InstanceUID() As String
    InstanceUID = cpInstanceUID
End Property

''''''''''''''
' BuiltInObject
''''''''''''''
Public Property Set BuiltInObject(oLbl As DataLabel)
    Set cpBuiltInObject = oLbl
End Property

Public Property Get BuiltInObject() As DataLabel
    Set BuiltInObject = cpBuiltInObject
End Property

''''''''''''''
' Visible
''''''''''''''
Public Property Let Visible(ByVal bVisible As Boolean)
    cpVisible = bVisible
End Property

Public Property Get Visible() As Boolean
    Visible = cpVisible
End Property

''''''''''''''
' FontSize
''''''''''''''
Public Property Let FontSize(ByVal lFontSize As Long)
    cpFontSize = lFontSize
    If Not Me.BuiltInObject Is Nothing Then Me.BuiltInObject.Format.TextFrame2.TextRange.Font.Size = lFontSize
    StoreProperty peTBL_MSHPATTS_FONTSIZE, lFontSize
End Property

Public Property Get FontSize() As Long
    FontSize = cpFontSize
End Property

''''''''''''''
' FontColor
''''''''''''''
Public Property Let FontColor(ByVal lFontColor As Long)
    cpFontColor = lFontColor
    If Not Me.BuiltInObject Is Nothing Then Me.BuiltInObject.Format.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = lFontColor
    StoreProperty peTBL_MSHPATTS_FONTCOLOR, lFontColor
End Property

Public Property Get FontColor() As Long
    FontColor = cpFontColor
End Property

''''''''''''''
' LineVisible
''''''''''''''
Public Property Let LineVisible(ByVal bLineVisible As Boolean)
    cpLineVisible = bLineVisible
    If Not Me.BuiltInObject Is Nothing Then Me.BuiltInObject.Format.Line.Visible = bLineVisible
    StoreProperty peTBL_MSHPATTS_LINEVISIBLE, bLineVisible
End Property

Public Property Get LineVisible() As Boolean
    LineVisible = cpLineVisible
End Property

''''''''''''''
' LineColor
''''''''''''''
Public Property Let LineColor(ByVal lLineColor As Long)
    cpLineColor = lLineColor
    If Not Me.BuiltInObject Is Nothing Then Me.BuiltInObject.Format.Line.ForeColor.RGB = lLineColor
    StoreProperty peTBL_MSHPATTS_LINECOLOR, lLineColor
End Property

Public Property Get LineColor() As Long
    LineColor = cpLineColor
End Property

''''''''''''''
' LineTransparency
''''''''''''''
'N.B: written on a displayed line only : a hidden one ignores it, and on a new label's automatic fill it would
'     draw a black fill
Public Property Let LineTransparency(ByVal sglLineTransparency As Single)
    cpLineTransparency = sglLineTransparency
    If Not Me.BuiltInObject Is Nothing Then
        With Me.BuiltInObject.Format.Line
            If .Visible Then .Transparency = sglLineTransparency
        End With
    End If
    StoreProperty peTBL_MSHPATTS_LINETRANSPARENCY, sglLineTransparency
End Property

Public Property Get LineTransparency() As Single
    LineTransparency = cpLineTransparency
End Property

''''''''''''''
' FillVisible
''''''''''''''
Public Property Let FillVisible(ByVal bFillVisible As Boolean)
    cpFillVisible = bFillVisible
    If Not Me.BuiltInObject Is Nothing Then Me.BuiltInObject.Format.Fill.Visible = bFillVisible
    StoreProperty peTBL_MSHPATTS_FILLVISIBLE, bFillVisible
End Property

Public Property Get FillVisible() As Boolean
    FillVisible = cpFillVisible
End Property

''''''''''''''
' FillColor
''''''''''''''
Public Property Let FillColor(ByVal lFillColor As Long)
    cpFillColor = lFillColor
    If Not Me.BuiltInObject Is Nothing Then Me.BuiltInObject.Format.Fill.ForeColor.RGB = lFillColor
    StoreProperty peTBL_MSHPATTS_FILLCOLOR, lFillColor
End Property

Public Property Get FillColor() As Long
    FillColor = cpFillColor
End Property

''''''''''''''
' FillTransparency
''''''''''''''
'N.B: written on a displayed fill only : a hidden one ignores it, and on a new label's automatic fill it would
'     draw a black fill
Public Property Let FillTransparency(ByVal sglFillTransparency As Single)
    cpFillTransparency = sglFillTransparency
    If Not Me.BuiltInObject Is Nothing Then
        With Me.BuiltInObject.Format.Fill
            If .Visible Then .Transparency = sglFillTransparency
        End With
    End If
    StoreProperty peTBL_MSHPATTS_FILLTRANSPARENCY, sglFillTransparency
End Property

Public Property Get FillTransparency() As Single
    FillTransparency = cpFillTransparency
End Property

''''''''''''''
'WordWrap
''''''''''''''
Public Property Let WordWrap(ByVal bWordWrap As Boolean)
    cpWordWrap = bWordWrap
    If Not Me.BuiltInObject Is Nothing Then Me.BuiltInObject.Format.TextFrame2.WordWrap = bWordWrap
    StoreProperty peTBL_MSHPATTS_WORDWRAP, bWordWrap
End Property

Public Property Get WordWrap() As Boolean
    WordWrap = cpWordWrap
End Property

''''''''''''''
'AutoText
''''''''''''''
Public Property Let AutoText(ByVal bAutoText As Boolean)
    cpAutoText = bAutoText
End Property

Public Property Get AutoText() As Boolean
    AutoText = cpAutoText
End Property

''''''''''''''
'Separator
''''''''''''''
Public Property Let Separator(ByVal sSeparator As String)
    cpSeparator = sSeparator
End Property

Public Property Get Separator() As String
    Separator = cpSeparator
End Property

''''''''''''''
'NumberFormat
''''''''''''''
Public Property Let NumberFormat(ByVal sNumberFormat As String)
    cpNumberFormat = sNumberFormat
    If Not Me.BuiltInObject Is Nothing Then
        Me.BuiltInObject.AutoText = True
        Me.BuiltInObject.NumberFormat = sNumberFormat
    End If
    StoreProperty peTBL_MSHPATTS_NUMBERFORMAT, sNumberFormat
End Property

Public Property Get NumberFormat() As String
    NumberFormat = cpNumberFormat
End Property

''''''''''''''
'DigitsCount
''''''''''''''
Public Property Let DigitsCount(ByVal iDigitsCount As Integer)
    cpDigitsCount = iDigitsCount
    StoreProperty peTBL_MSHPATTS_DIGITSCOUNT, iDigitsCount
End Property

Public Property Get DigitsCount() As Integer
    DigitsCount = cpDigitsCount
End Property

''''''''''''''
'ShowSeriesName
''''''''''''''
Public Property Let ShowSeriesName(ByVal bShowSeriesName As Boolean)
    cpShowSeriesName = bShowSeriesName
    If Not Me.BuiltInObject Is Nothing Then Me.BuiltInObject.ShowSeriesName = bShowSeriesName
    StoreProperty peTBL_MSHPATTS_SHOWSERIESNAME, bShowSeriesName
End Property

Public Property Get ShowSeriesName() As Boolean
    ShowSeriesName = cpShowSeriesName
End Property

''''''''''''''
'ShowCategoryName
''''''''''''''
Public Property Let ShowCategoryName(ByVal bShowCategoryName As Boolean)
    cpShowCategoryName = bShowCategoryName
    If Not Me.BuiltInObject Is Nothing Then Me.BuiltInObject.ShowCategoryName = bShowCategoryName
    StoreProperty peTBL_MSHPATTS_SHOWCATEGORYNAME, bShowCategoryName
End Property

Public Property Get ShowCategoryName() As Boolean
    ShowCategoryName = cpShowCategoryName
End Property

''''''''''''''
'ShowValue
''''''''''''''
Public Property Let ShowValue(ByVal bShowValue As Boolean)
    cpShowValue = bShowValue
    If Not Me.BuiltInObject Is Nothing Then Me.BuiltInObject.ShowValue = bShowValue
    StoreProperty peTBL_MSHPATTS_SHOWVALUE, bShowValue
End Property

Public Property Get ShowValue() As Boolean
    ShowValue = cpShowValue
End Property

''''''''''''''
'ShowValueX
''''''''''''''
Public Property Let ShowValueX(ByVal bShowValueX As Boolean)
    cpShowValueX = bShowValueX
    If Not Me.BuiltInObject Is Nothing Then Me.BuiltInObject.ShowValueX = bShowValueX
End Property

Public Property Get ShowValueX() As Boolean
    ShowValueX = cpShowValueX
End Property

''''''''''''''
'ShowValueY
''''''''''''''
Public Property Let ShowValueY(ByVal bShowValueY As Boolean)
    cpShowValueY = bShowValueY
    If Not Me.BuiltInObject Is Nothing Then Me.BuiltInObject.ShowValueY = bShowValueY
End Property

Public Property Get ShowValueY() As Boolean
    ShowValueY = cpShowValueY
End Property

''''''''''''''
'ShowBubbleSize
''''''''''''''
Public Property Let ShowBubbleSize(ByVal bShowBubbleSize As Boolean)
    cpShowBubbleSize = bShowBubbleSize
    If Not Me.BuiltInObject Is Nothing Then Me.BuiltInObject.ShowBubbleSize = bShowBubbleSize
    StoreProperty peTBL_MSHPATTS_SHOWBUBBLESIZE, bShowBubbleSize
End Property

Public Property Get ShowBubbleSize() As Boolean
    ShowBubbleSize = cpShowBubbleSize
End Property

''''''''''''''
'ShowPercentage
''''''''''''''
Public Property Let ShowPercentage(ByVal bShowPercentage As Boolean)
    cpShowPercentage = bShowPercentage
    If Not Me.BuiltInObject Is Nothing Then Me.BuiltInObject.ShowPercentage = bShowPercentage
    StoreProperty peTBL_MSHPATTS_SHOWPERCENTAGE, bShowPercentage
End Property

Public Property Get ShowPercentage() As Boolean
    ShowPercentage = cpShowPercentage
End Property

''''''''''''''
'NumberFormatInPercent
''''''''''''''
Public Property Let NumberFormatInPercent(ByVal bNumberFormatInPercent As Boolean)
    cpNumberFormatInPercent = bNumberFormatInPercent
    Me.NumberFormat = Me.ParentMap.Parent.MapsNumbersUtils.SetNumberFormatPercent(Me.NumberFormat, bNumberFormatInPercent)
    StoreProperty peTBL_MSHPATTS_SHOWPERCENTAGE, bNumberFormatInPercent   'reloaded from this column (cf. ReloadDLabelTextAndFormatting)
End Property

Public Property Get NumberFormatInPercent() As Boolean
    NumberFormatInPercent = cpNumberFormatInPercent
End Property

''''''''''''''
'ShowLegendKey
''''''''''''''
Public Property Let ShowLegendKey(ByVal bShowLegendKey As Boolean)
    cpShowLegendKey = bShowLegendKey
    If Not Me.BuiltInObject Is Nothing Then Me.BuiltInObject.ShowLegendKey = bShowLegendKey
    StoreProperty peTBL_MSHPATTS_SHOWLEGENDKEY, bShowLegendKey
End Property

Public Property Get ShowLegendKey() As Boolean
    ShowLegendKey = cpShowLegendKey
End Property

''''''''''''''
'Position
''''''''''''''
Public Property Let Position(ByVal xlPosition As XlDataLabelPosition)
    
    On Error GoTo ErrH:
    
Dim vPos As Variant

    cpPosition = xlPosition
        
    If Not Me.BuiltInObject Is Nothing Then
        On Error Resume Next
        vPos = Me.BuiltInObject.Position
        If Err.Number <> 0 Then
           Err.Clear
            On Error GoTo ErrH:
        Else
           On Error GoTo ErrH:
            If Not vPos = cpPosition Then Me.BuiltInObject.Position = cpPosition
        End If
    End If
    
    StoreProperty peTBL_MSHPATTS_POSITION, xlPosition

    Exit Property

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataSeriesLabel.Position(Let)", Err.Description, Erl

End Property

Public Property Get Position() As XlDataLabelPosition
    Position = cpPosition
End Property


'----------------------------------------------------------
' Methods
'----------------------------------------------------------

'----------------------------------------------------------
'-- Purpose       : Applies the default label formatting (font, wrapping, number format and
'                   content flags) per the chart type
'-- Prerequisites : Me>Parent>Parent>Chart is set
'-- Invoked       : mxDataChart>SetSeriesDataLabelsVisible
'-- Args          : none
'----------------------------------------------------------
Public Sub DefaultLabelFormatting()

    On Error GoTo ErrH:

    With Me
    
'---- AutoText
    .AutoText = True
    
'---- Hides Line
    .LineVisible = False

'---- Forgets a previous transparency : the label just created has none, its automatic fill must not be written
    cpLineTransparency = 0
    cpFillTransparency = 0
    StoreProperty peTBL_MSHPATTS_LINETRANSPARENCY, 0
    StoreProperty peTBL_MSHPATTS_FILLTRANSPARENCY, 0
    
'---- Sets Text wrapping
    .WordWrap = msoFalse

'---- Sets font size
    .FontSize = Me.ParentMap.DataShapes.DataShapesFormatter.DEFAULTFONTSIZE
    
'---- Sets text format
    .Separator = "" & Chr(13) & ""
    
    .AutoText = True
            
'---- Sets DigitsCount and NumberFormat
    .DigitsCount = Me.ParentMap.DataShapes.DataShapesFormatter.DEFAULTDIGITSCOUNT
    .NumberFormatInPercent = False
    .NumberFormat = "#" & Chr(160) & "##0" & Application.DecimalSeparator & Application.WorksheetFunction.Rept("0", Me.DigitsCount) 'N.B:constant
    
'---- Defines content
    .ShowCategoryName = False
    .ShowLegendKey = False
    .ShowSeriesName = False
    Select Case .ParentMap.DataShapeTypes.GetDShapeTypeFromXlChartType(.Parent.Parent.Chart.ChartType)
        Case peOBJ_MTYPES_DSHPTYP_BARCHART
            .Position = xlLabelPositionOutsideEnd
            .ShowValue = True
        Case peOBJ_MTYPES_DSHPTYP_CCLCHART
            .Position = xlLabelPositionAbove
            .ShowValue = False
            .ShowBubbleSize = True
        Case peOBJ_MTYPES_DSHPTYP_PIECHART
            .ShowPercentage = False
            .ShowValue = True
    End Select
    End With

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataSeriesLabel.DefaultLabelFormatting", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Restores the label text and all its formatting from the backup table
'-- Prerequisites : Me>ParentMap>MapShapes>MapShapesAttributesTable holds the snapshot
'-- Invoked       : mxDataChart>SetSeriesDataLabelsVisible ; mxDataSeriesLabels>LoadDSeriesLabels
'-- Args          : none
'----------------------------------------------------------
Public Sub ReloadDLabelTextAndFormatting()

    On Error GoTo ErrH:

Dim gpcTbl  As gpcTable
Dim sLblUID As String
    
    Set gpcTbl = Me.ParentMap.MapShapes.MapShapesAttributesTable

    With Me
    sLblUID = Me.InstanceUID
    
        .FontSize = gpcTbl(peTBL_MSHPATTS_FONTSIZE, sLblUID)
        .FontColor = gpcTbl(peTBL_MSHPATTS_FONTCOLOR, sLblUID)
        .LineVisible = gpcTbl(peTBL_MSHPATTS_LINEVISIBLE, sLblUID)
        .LineColor = gpcTbl(peTBL_MSHPATTS_LINECOLOR, sLblUID)
        .LineTransparency = gpcTbl(peTBL_MSHPATTS_LINETRANSPARENCY, sLblUID)
        .FillVisible = gpcTbl(peTBL_MSHPATTS_FILLVISIBLE, sLblUID)
        .FillColor = gpcTbl(peTBL_MSHPATTS_FILLCOLOR, sLblUID)
        .FillTransparency = gpcTbl(peTBL_MSHPATTS_FILLTRANSPARENCY, sLblUID)
        .WordWrap = gpcTbl(peTBL_MSHPATTS_WORDWRAP, sLblUID)
        .AutoText = True
        .Separator = "" & Chr(13) & ""
        .NumberFormat = gpcTbl(peTBL_MSHPATTS_NUMBERFORMAT, sLblUID)
        .DigitsCount = gpcTbl(peTBL_MSHPATTS_DIGITSCOUNT, sLblUID)
        .ShowSeriesName = gpcTbl(peTBL_MSHPATTS_SHOWSERIESNAME, sLblUID)
        .ShowCategoryName = gpcTbl(peTBL_MSHPATTS_SHOWCATEGORYNAME, sLblUID)
        .ShowValue = gpcTbl(peTBL_MSHPATTS_SHOWVALUE, sLblUID)
        '.ShowValueX = gpcTbl.GetList("").Item(sLblUID)
        '.ShowValueY = gpcTbl.GetList("").Item(sLblUID)
        .ShowBubbleSize = gpcTbl(peTBL_MSHPATTS_SHOWBUBBLESIZE, sLblUID)
        If Me.MapIDsHandler.IsMxChartType(sLblUID, pePie) Then
            .ShowPercentage = gpcTbl(peTBL_MSHPATTS_SHOWPERCENTAGE, sLblUID)
        Else
            .NumberFormatInPercent = gpcTbl(peTBL_MSHPATTS_SHOWPERCENTAGE, sLblUID)
        End If
        .ShowLegendKey = gpcTbl(peTBL_MSHPATTS_SHOWLEGENDKEY, sLblUID)
        .Position = gpcTbl(peTBL_MSHPATTS_POSITION, sLblUID)
 
    End With

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataSeriesLabel.ReloadDLabelTextAndFormatting", Err.Description, Erl
    
End Sub

'----------------------------------------------------------
'-- Purpose       : On undo, re-applies to the data label only the requested categories
'                   (decomposes ReloadDLabelTextAndFormatting per category)
'-- Prerequisites : Me>ParentMap>MapShapes>MapShapesAttributesTable holds the snapshot
'-- Invoked       : mxMapShapes>RestoreFormattingSnapshot
'-- Args          : eCategories = bitmask of peFCT_UFRLDA_CATGRIES_OPTIONS
'----------------------------------------------------------
Public Sub ReloadFormatting(ByVal eCategories As peFCT_UFRLDA_CATGRIES_OPTIONS)

    On Error GoTo ErrH:

Dim gpcTbl          As gpcTable
Dim sLblUID         As String

    Set gpcTbl = Me.ParentMap.MapShapes.MapShapesAttributesTable
    sLblUID = Me.InstanceUID

    With Me
        If (eCategories And peFCT_UFRLDA_CATGRIE_FONT) <> 0 Then
            .FontSize = gpcTbl(peTBL_MSHPATTS_FONTSIZE, sLblUID)
            .FontColor = gpcTbl(peTBL_MSHPATTS_FONTCOLOR, sLblUID)
        End If

        If (eCategories And peFCT_UFRLDA_CATGRIE_LINE) <> 0 Then
            .LineVisible = gpcTbl(peTBL_MSHPATTS_LINEVISIBLE, sLblUID)
            .LineColor = gpcTbl(peTBL_MSHPATTS_LINECOLOR, sLblUID)
            .LineTransparency = gpcTbl(peTBL_MSHPATTS_LINETRANSPARENCY, sLblUID)
        End If

        If (eCategories And peFCT_UFRLDA_CATGRIE_FILL) <> 0 Then
            .FillVisible = gpcTbl(peTBL_MSHPATTS_FILLVISIBLE, sLblUID)
            .FillColor = gpcTbl(peTBL_MSHPATTS_FILLCOLOR, sLblUID)
            .FillTransparency = gpcTbl(peTBL_MSHPATTS_FILLTRANSPARENCY, sLblUID)
        End If

        If (eCategories And peFCT_UFRLDA_CATGRIE_TEXT) <> 0 Then
            .WordWrap = gpcTbl(peTBL_MSHPATTS_WORDWRAP, sLblUID)
            .NumberFormat = gpcTbl(peTBL_MSHPATTS_NUMBERFORMAT, sLblUID)
            .DigitsCount = gpcTbl(peTBL_MSHPATTS_DIGITSCOUNT, sLblUID)
        End If

        If (eCategories And peFCT_UFRLDA_CATGRIE_LABELCONTENT) <> 0 Then
            .AutoText = True
            .Separator = "" & Chr(13) & ""
            .ShowSeriesName = gpcTbl(peTBL_MSHPATTS_SHOWSERIESNAME, sLblUID)
            .ShowCategoryName = gpcTbl(peTBL_MSHPATTS_SHOWCATEGORYNAME, sLblUID)
            .ShowValue = gpcTbl(peTBL_MSHPATTS_SHOWVALUE, sLblUID)
            .ShowBubbleSize = gpcTbl(peTBL_MSHPATTS_SHOWBUBBLESIZE, sLblUID)
            If Me.MapIDsHandler.IsMxChartType(sLblUID, pePie) Then
                .ShowPercentage = gpcTbl(peTBL_MSHPATTS_SHOWPERCENTAGE, sLblUID)
            Else
                .NumberFormatInPercent = gpcTbl(peTBL_MSHPATTS_SHOWPERCENTAGE, sLblUID)
            End If
            .ShowLegendKey = gpcTbl(peTBL_MSHPATTS_SHOWLEGENDKEY, sLblUID)
        End If

        If (eCategories And peFCT_UFRLDA_CATGRIE_POSITION) <> 0 Then
            .Position = gpcTbl(peTBL_MSHPATTS_POSITION, sLblUID)
        End If
    End With

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataSeriesLabel.ReloadFormatting", Err.Description, Erl

End Sub


'----------------------------------------------------------
'-- Purpose       : Pushes the stored formatting (fill, line, font, text, content flags) back
'                   onto the built-in DataLabel and makes it visible
'-- Prerequisites : Me>BuiltInObject is set
'-- Invoked       : mxDataChart>SetSeriesDataLabelsVisible
'-- Args          : none
'----------------------------------------------------------
Public Sub ApplyPreviousLabelFormatting()

    On Error GoTo ErrH:

    With Me.BuiltInObject
    
        With .Format
    
        'Fill : the color first, it turns a new label's automatic fill into a real one
        .Fill.ForeColor.RGB = Me.FillColor
        .Fill.Transparency = Me.FillTransparency
        .Fill.Visible = Me.FillVisible
        
        'Line : shown first, a hidden automatic line ignores what is written on it
        .Line.Visible = Me.LineVisible
        If Me.LineVisible Then
            .Line.ForeColor.RGB = Me.LineColor
            .Line.Transparency = Me.LineTransparency
        End If
        
        'Font
        .TextFrame2.TextRange.Font.Fill.ForeColor.RGB = Me.FontColor
        .TextFrame2.TextRange.Font.Size = Me.FontSize
        
        'Text wrapping
        .TextFrame2.WordWrap = Me.WordWrap
        
        End With
        
        'Text format
        .Separator = Me.Separator
        .AutoText = Me.AutoText
        .NumberFormat = Me.NumberFormat
        
        'Text content
        .ShowCategoryName = Me.ShowCategoryName
        .ShowSeriesName = Me.ShowSeriesName
        .ShowValue = Me.ShowValue
        If MapIDsHandler.IsMxChartType(Me.InstanceUID, peCircle) Then .ShowBubbleSize = Me.ShowBubbleSize
        If MapIDsHandler.IsMxChartType(Me.InstanceUID, pePie) Then .ShowPercentage = Me.ShowPercentage
        .ShowLegendKey = Me.ShowLegendKey
        
        'Visible
        Me.Visible = True

    End With

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataSeriesLabel.ApplyPreviousLabelFormatting", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Mirrors a label property into the MapShapes attributes table (skipped
'                   while the map is loading)
'-- Prerequisites : Me>ParentMap>MapShapes>MapShapesAttributesTable holds the target list
'-- Invoked       : Me (17 procedures)
'-- Args          : lListIndex = target list key ; vValue = value to store
'----------------------------------------------------------
Private Sub StoreProperty( _
    ByVal lListIndex As peTBL_LSKEYS_MSHPATTS, ByVal vValue As Variant)

    On Error GoTo ErrH:

    With Me.ParentMap
    If .LoadingInProgress Then Exit Sub
    .MapShapes.MapShapesAttributesTable(lListIndex, Me.InstanceUID) = vValue
    End With

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataSeriesLabel.StoreProperty", Err.Description, Erl
    
End Sub


'----------------------------------------------------------
' Events (Class)
'----------------------------------------------------------
Private Sub Class_Initialize()
    #If mxDEBUG Then
    plDataSeriesLabelInstances = plDataSeriesLabelInstances + 1
    #End If
End Sub

Private Sub Class_Terminate()
    #If mxDEBUG Then
    plDataSeriesLabelInstances = plDataSeriesLabelInstances - 1
    #End If
End Sub
