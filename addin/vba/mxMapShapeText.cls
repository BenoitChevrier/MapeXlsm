VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "mxMapShapeText"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
'******************************************************************************
' MapeXlsm project - (c) B. Chevrier
' SPDX-License-Identifier: LicenseRef-MapeXlsm-1.1
' Licensed under the MapeXlsm License 1.1
' https://mapexlsm.fr/licence
' Third-party notices : see the NOTICE file
'******************************************************************************

'------------------------------------------------------------------------------
'
' Class name    : mxMapShapeText
' Hierarchy     : ThisWorkbook > mxMaps > mxMap > mxMapShapes > mxMapShape > mxMapShapeText
' Purpose       : Embeds the text of a map shape (any type) and its formatting
'                 (font, fill, line, number format), mirrored to the attributes table
' Depends on    : mxMap, mxMapIDsHandler, mxSectorsGroup, mxSector, gpcTable
'
'------------------------------------------------------------------------------


'--------------------------------------
' Properties
'--------------------------------------
' Parent                                Object                              Read-Write  : write-once ; the owning map shape
' ParentMap                             mxMap                               Read-Write  : parent map
' MapIDsHandler                         mxMapIDsHandler                     Read-Only   : map strings handler
' TextBuiltInParent                     Object                              Read-Write  : native object holding the shape text
' Text                                  String                              Read-Write  : the text
' RawValue                              Double                              Read-Write  : unformatted numeric value, persisted with the shape
' TextVisible                           Boolean                             Read-Write  : is the text visible
' FontSize                              Single                              Read-Write  : font size
' FontColor                             Long                                Read-Write  : font color
' IsTextNumeric                         Boolean                             Read-Write  : is the text numeric
' DigitsCount                           Integer                             Read-Write  : digits count
' IsNumberFormatInPercent               Boolean                             Read-Write  : is the number format a percentage
' NumberFormat                          String                              Read-Write  : format string for Format(Text, ...)
' AutoSize                              MsoAutoSize                         Read-Write  : word-wrapping mode
' FillVisible                           Boolean                             Read-Write  : is the fill displayed
' FillColor                             Long                                Read-Write  : fill color
' LineVisible                           Boolean                             Read-Write  : is the line displayed
' LineColor                             Long                                Read-Write  : line color
'--------------------------------------

'--------------------------------------
' Methods
'--------------------------------------
' Public  InitTextBuiltInParent         ()                                              : binds TextBuiltInParent to the parent's native text
' Public  InitTextAndFormatting         ()                                              : initializes the text and all its formatting
' Friend  InitHiddenTextAndFormatting   ()                                              : initializes the formatting of a text kept off the shape
' Private CaptureFillAndLine            ()                                              : captures the shape's fill and line into the model' Public  InitText                      ()                                              : derives the text content from the parent shape
' Public  SetValueText                  (ByVal dblValue As Double)                      : sets a value as the text, formatted, with its raw value
' Public  FormatValuePart               (ByVal dblValue As Double) As String            : records a value (raw, numeric, decimals) and returns it formatted
' Public  SetNumberFormat               (iDigitsCount As Integer, _
'                                        bIsNumberFormatInPercent As Boolean)           : applies the number format to the text
' Public  DisplayText                   (ByVal bIsTextDisplayed As Boolean)             : shows or hides the text
' Private StoreProperty                 (ByVal lListIndex As peTBL_LSKEYS_MSHPATTS, _
'                                        ByVal vValue As Variant)                       : mirrors a property into the attributes table
' Public  ReloadTextAndFormatting       ()                                              : restores text and formatting from the attributes
' Public  ReloadFormatting              (ByVal eCategories As _
'                                        peFCT_UFRLDA_CATGRIES_OPTIONS)                 : re-applies requested categories on undo
'--------------------------------------

Option Explicit


'----- Class properties variables
Private cpParent                        As Object
Private cpParentMap                     As mxMap
Private cpMapIDsHandler                 As mxMapIDsHandler

Private cpTextBuiltInParent             'type varies according to object type
Private cpText                          As String
Private cpRawValue                      As Double

Private cpTextVisible                   As Boolean

Private cpFontSize                      As Single
Private cpFontColor                     As Long

Private cpIsTextNumeric                 As Boolean
Private cpDigitsCount                   As Integer
Private cpIsNumberFormatInPercent       As Boolean
Private cpNumberFormat                  As String

Private cpAutoSize                      As MsoAutoSize

Private cpFillVisible                   As Boolean
Private cpFillColor                     As Long
Private cpLineVisible                   As Boolean
Private cpLineColor                     As Long

'----- Class constants
Private Const sglDEFAULTFONTSIZE        As Single = 8
Private Const ciDEFAULTDIGITSCOUNT      As Integer = -1
Private Const ciFIRSTDIGITSCOUNT        As Integer = 1      'a value shown for the first time : the default of the form's "Decimals" box


'----------------------------------------------------------
' Properties
'----------------------------------------------------------

''''''''''''''
' Parent
''''''''''''''
Public Property Set Parent(ByVal oParent As Object)
    If (cpParent Is Nothing) Or (oParent Is Nothing) Then Set cpParent = oParent
End Property

Public Property Get Parent() As Object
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
' TextBuiltInParent
''''''''''''''
Public Property Set TextBuiltInParent(ByVal vTextBuiltInParent As Object)
    Set cpTextBuiltInParent = vTextBuiltInParent
End Property

Public Property Get TextBuiltInParent() As Object
    If IsEmpty(cpTextBuiltInParent) Or IsNull(cpTextBuiltInParent) Then
        Set cpTextBuiltInParent = Nothing
    End If
    Set TextBuiltInParent = cpTextBuiltInParent
End Property

''''''''''''''
' Text
''''''''''''''
Public Property Let Text(ByVal sText As String)
    cpText = sText
    StoreProperty peTBL_MSHPATTS_TEXT, sText
End Property

Public Property Get Text() As String
    Text = cpText
End Property

''''''''''''''
' RawValue
''''''''''''''
Public Property Let RawValue(ByVal dblValue As Double)
    cpRawValue = dblValue
    StoreProperty peTBL_MSHPATTS_RAWVALUE, dblValue
End Property
Public Property Get RawValue() As Double
    RawValue = cpRawValue
End Property

''''''''''''''
' TextVisible
''''''''''''''
Public Property Let TextVisible(ByVal bTextVisible As Boolean)
    cpTextVisible = bTextVisible
    StoreProperty peTBL_MSHPATTS_TEXTVISIBLE, bTextVisible
End Property

Public Property Get TextVisible() As Boolean
    TextVisible = cpTextVisible
End Property

''''''''''''''
' FontSize
''''''''''''''
Public Property Let FontSize(ByVal sglFontSize As Single)
    
    On Error GoTo ErrH:
    
Dim sglSize As Single

    If Me.TextBuiltInParent Is Nothing Then Exit Property
    
    If Me.ParentMap.LoadingInProgress Then cpFontSize = sglFontSize: Exit Property
    
    If Me.TextBuiltInParent.Text = vbNullString Then Exit Property
    
    cpFontSize = sglFontSize
    sglSize = Me.TextBuiltInParent.Font.Size
    If sglFontSize < 1 Then sglFontSize = 1
    If sglSize <> sglFontSize Then Me.TextBuiltInParent.Font.Size = sglFontSize
    
    StoreProperty peTBL_MSHPATTS_FONTSIZE, sglFontSize
    
    Exit Property

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapShapeText.FontSize(Let)", Err.Description, Erl

End Property

Public Property Get FontSize() As Single
    FontSize = cpFontSize
End Property

''''''''''''''
' FontColor
''''''''''''''
Public Property Let FontColor(ByVal lFontColor As Long)
    
    On Error GoTo ErrH:

Dim lColor As Long

    If Me.TextBuiltInParent Is Nothing Then Exit Property
    
    If Me.ParentMap.LoadingInProgress Then cpFontColor = lFontColor: Exit Property
    
    If Me.TextBuiltInParent.Text = vbNullString Then Exit Property
    
    cpFontColor = lFontColor
    lColor = Me.TextBuiltInParent.Font.Fill.ForeColor.RGB
    If lColor <> lFontColor Then Me.TextBuiltInParent.Font.Fill.ForeColor.RGB = lFontColor
    
    StoreProperty peTBL_MSHPATTS_FONTCOLOR, lFontColor
    
    Exit Property

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapShapeText.FontColor(Let)", Err.Description, Erl
    
End Property

Public Property Get FontColor() As Long
    FontColor = cpFontColor
End Property

''''''''''''''
' IsTextNumeric
''''''''''''''
Public Property Let IsTextNumeric(ByVal bIsTextNumeric As Boolean)
    cpIsTextNumeric = bIsTextNumeric
    StoreProperty peTBL_MSHPATTS_ISTEXTNUMERIC, bIsTextNumeric
End Property

Public Property Get IsTextNumeric() As Boolean
    IsTextNumeric = cpIsTextNumeric
End Property

''''''''''''''
' DigitsCount
''''''''''''''
Public Property Let DigitsCount(ByVal iDigitsCount As Integer)
    cpDigitsCount = iDigitsCount
    StoreProperty peTBL_MSHPATTS_DIGITSCOUNT, iDigitsCount
End Property

Public Property Get DigitsCount() As Integer
    DigitsCount = cpDigitsCount
End Property

''''''''''''''
' IsNumberFormatInPercent
''''''''''''''
Public Property Let IsNumberFormatInPercent(ByVal bIsNumberFormatInPercent As Boolean)
    cpIsNumberFormatInPercent = bIsNumberFormatInPercent
    StoreProperty peTBL_MSHPATTS_ISNUMBERFORMATINPERCENT, bIsNumberFormatInPercent
End Property

Public Property Get IsNumberFormatInPercent() As Boolean
    IsNumberFormatInPercent = cpIsNumberFormatInPercent
End Property

''''''''''''''
' NumberFormat
''''''''''''''
Public Property Let NumberFormat(ByVal sNumberFormat As String)
    cpNumberFormat = sNumberFormat
    StoreProperty peTBL_MSHPATTS_NUMBERFORMAT, sNumberFormat
End Property

Public Property Get NumberFormat() As String
    NumberFormat = cpNumberFormat
End Property

''''''''''''''
' AutoSize
''''''''''''''
Public Property Let AutoSize(ByVal xleAutoSize As MsoAutoSize)
    cpAutoSize = xleAutoSize
    Me.TextBuiltInParent.Parent.AutoSize = cpAutoSize
End Property

Public Property Get AutoSize() As MsoAutoSize
    AutoSize = cpAutoSize
End Property

''''''''''''''
' FillVisible
''''''''''''''
Public Property Let FillVisible(ByVal bFillVisible As Boolean)
    
    On Error GoTo ErrH:

Dim bVisible As Boolean

    If Me.TextBuiltInParent Is Nothing Then Exit Property
    
    cpFillVisible = bFillVisible
    bVisible = Me.TextBuiltInParent.Parent.Parent.Fill.Visible
    If bVisible <> bFillVisible Then Me.TextBuiltInParent.Parent.Parent.Fill.Visible = bFillVisible
        
    If Not Me.ParentMap.LoadingInProgress Then StoreProperty peTBL_MSHPATTS_FILLVISIBLE, bFillVisible
    
    Exit Property

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapShapeText.FillVisible(Let)", Err.Description, Erl
        
End Property

Public Property Get FillVisible() As Boolean
    FillVisible = cpFillVisible
End Property

''''''''''''''
' FillColor
''''''''''''''
Public Property Let FillColor(ByVal lFillColor As Long)
    
    On Error GoTo ErrH:

Dim lColor As Long

    If Me.TextBuiltInParent Is Nothing Then Exit Property
    
    cpFillColor = lFillColor
    lColor = Me.TextBuiltInParent.Parent.Parent.Fill.ForeColor.RGB
    If lColor <> lFillColor Then Me.TextBuiltInParent.Parent.Parent.Fill.ForeColor.RGB = lFillColor
    
    If Not Me.ParentMap.LoadingInProgress Then StoreProperty peTBL_MSHPATTS_FILLCOLOR, lFillColor
    
    Exit Property

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapShapeText.FillColor(Let)", Err.Description, Erl
    
End Property

Public Property Get FillColor() As Long
    FillColor = cpFillColor
End Property

''''''''''''''
' LineVisible
''''''''''''''
Public Property Let LineVisible(ByVal bLineVisible As Boolean)
    
    On Error GoTo ErrH:

Dim bVisible As Boolean

    If Me.TextBuiltInParent Is Nothing Then Exit Property
    
    cpLineVisible = bLineVisible
    bVisible = Me.TextBuiltInParent.Parent.Parent.Line.Visible
    If bVisible <> bLineVisible Then Me.TextBuiltInParent.Parent.Parent.Line.Visible = bLineVisible
    
    If Not Me.ParentMap.LoadingInProgress Then StoreProperty peTBL_MSHPATTS_LINEVISIBLE, bLineVisible
    
    Exit Property

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapShapeText.LineVisible(Let)", Err.Description, Erl
        
End Property

Public Property Get LineVisible() As Boolean
    LineVisible = cpLineVisible
End Property

''''''''''''''
' LineColor
''''''''''''''
Public Property Let LineColor(ByVal lLineColor As Long)

    On Error GoTo ErrH:

Dim lColor As Long

    If Me.TextBuiltInParent Is Nothing Then Exit Property
    
    cpLineColor = lLineColor
    lColor = Me.TextBuiltInParent.Parent.Parent.Line.ForeColor.RGB
    If lColor <> lLineColor Then Me.TextBuiltInParent.Parent.Parent.Line.ForeColor.RGB = lLineColor
    
    If Not Me.ParentMap.LoadingInProgress Then StoreProperty peTBL_MSHPATTS_LINECOLOR, lLineColor
    
    Exit Property

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapShapeText.LineColor(Let)", Err.Description, Erl

End Property

Public Property Get LineColor() As Long
    LineColor = cpLineColor
End Property


'----------------------------------------------------------
' Methods
'----------------------------------------------------------

'----------------------------------------------------------
'-- Purpose       : Binds TextBuiltInParent to the parent shape's native text object,
'                   dispatching on the parent type
'-- Prerequisites : Me>Parent is set
'-- Invoked       : mxBackgroundShapes>AddBgShape ; mxDataChart>SetChartTitleVisible ;
'                   mxDataShapes>AddDataShape ; mxGeoCodedShapes>AddGCShape, >ShowLabels ; mxMap>RelabelMap ;
'                   mxSectorShapes>AddSectorShape
'-- Args          : none
'----------------------------------------------------------
Public Sub InitTextBuiltInParent()

    On Error GoTo ErrH:

    With Me
    Select Case TypeName(.Parent)
        Case "mxSectorShape", "mxGeoCodedShape", "mxBackgroundShape"
            Set .TextBuiltInParent = .Parent.BuiltInShapeObj.TextFrame2.TextRange
        Case "mxLegendShape"
            'Nothing
        Case "mxDataShapeBarChart", "mxDataShapeCircleChart", "mxDataShapePieChart"
            If .Parent.DataChart.Chart.HasTitle Then
                Set .TextBuiltInParent = .Parent.DataChart.Chart.ChartTitle.Format.TextFrame2.TextRange
            End If
        Case "mxDataShapeLabel"
            Set .TextBuiltInParent = .Parent.BuiltInShapeObj.TextFrame2.TextRange
    End Select
    End With
    
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapShapeText.InitTextBuiltInParent", Err.Description, Erl
    
End Sub

'----------------------------------------------------------
'-- Purpose       : Initializes the text and all its formatting (fill, line, font, number
'                   format, visibility) from the parent shape
'-- Prerequisites : Me>TextBuiltInParent is bound (via InitTextBuiltInParent)
'-- Invoked       : mxBackgroundShapes>AddBgShape ; mxDataChart>SetChartTitleVisible ;
'                   mxDataShapes>AddDataShape ; mxGeoCodedShapes>AddGCShape ; mxSectorShapes>AddSectorShape
'-- Args          : none
'----------------------------------------------------------
Public Sub InitTextAndFormatting()

    On Error GoTo ErrH:

    With Me

    '-- .Text
    InitText
    
    '-- Captures fill & line drawn state into the attributes table so it holds all MapShapeText
    '   (requisit for MapShapesAttributes to be cloned)
    CaptureFillAndLine
    
    '-- .TextVisible
    '   N.B: background shapes never display their label
    If .Text = vbNullString Then Exit Sub
    If TypeName(Me.Parent) = "mxBackgroundShape" Then
        .TextVisible = False
        Exit Sub
    End If
    .TextVisible = True
    
    '-- .IsTextNumeric, .DigitsCount, .IsNumberFormatInPercent: a value text gets them together with the text, from Me>SetValueText
    If .IsTextNumeric Then
        SetNumberFormat .DigitsCount, .IsNumberFormatInPercent
    Else
        .DigitsCount = ciDEFAULTDIGITSCOUNT
    End If
    
    '-- .FontSize
    If Not Me.ParentMap.LoadingInProgress Then
        Me.FontSize = sglDEFAULTFONTSIZE
    Else
        If Me.TextBuiltInParent.Font.Size = 0 Then Me.FontSize = sglDEFAULTFONTSIZE
        Me.FontSize = Me.TextBuiltInParent.Font.Size
    End If
  
    '-- .FontColor
    If Not Me.ParentMap.LoadingInProgress Then
        Me.FontColor = vbBlack
    Else
        Me.FontColor = Me.TextBuiltInParent.Font.Fill.ForeColor.RGB
    End If
    
    '-- .AutoSize
    If TypeName(.Parent) = "mxDataShapeLabel" Then .Parent.FormatTextWrapping

    
    End With
    
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapShapeText.InitTextAndFormatting", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Initializes the formatting of a text kept off the shape : the model and the
'                   attributes table get it, the shape's text is never written
'-- Prerequisites : Me>TextBuiltInParent is bound ; Me>Text is set ; the shape holds no text
'-- Invoked       : mxGeoCodedShapes>AddGCShape
'-- Args          : none
'-- N.B           : the font setters skip a shape without text : the default font goes to the model
'                   directly, for the day the text is shown (mxGeoCodedShapes>ShowLabels)
'----------------------------------------------------------
Friend Sub InitHiddenTextAndFormatting()

    On Error GoTo ErrH:

    CaptureFillAndLine

    Me.TextVisible = False
    Me.DigitsCount = ciDEFAULTDIGITSCOUNT

    cpFontSize = sglDEFAULTFONTSIZE
    StoreProperty peTBL_MSHPATTS_FONTSIZE, cpFontSize
    cpFontColor = vbBlack
    StoreProperty peTBL_MSHPATTS_FONTCOLOR, cpFontColor

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapShapeText.InitHiddenTextAndFormatting", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Captures the fill and line state of the parent shape into the model and the
'                   attributes table
'-- Prerequisites : none - an unbound TextBuiltInParent is a no-op
'-- Invoked       : Me>InitHiddenTextAndFormatting, >InitTextAndFormatting
'-- Args          : none
'----------------------------------------------------------
Private Sub CaptureFillAndLine()

    On Error GoTo ErrH:

Dim oAttribsHdler As Object

    If Me.TextBuiltInParent Is Nothing Then Exit Sub

    Set oAttribsHdler = Me.TextBuiltInParent.Parent.Parent
    Me.FillVisible = CBool(oAttribsHdler.Fill.Visible)
    Me.FillColor = oAttribsHdler.Fill.ForeColor.RGB
    Me.LineVisible = CBool(oAttribsHdler.Line.Visible)
    Me.LineColor = oAttribsHdler.Line.ForeColor.RGB

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapShapeText.CaptureFillAndLine", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Derives the text content from the parent shape, dispatching on its type
'-- Prerequisites : all parent properties are initialized
'-- Invoked       : Me>InitTextAndFormatting ; mxDataShapeLabel>RefreshText ; mxMap>RelabelMap
'-- Args          : none
'-- N.B           : a value text goes through Me>SetValueText, which sets its raw value and format too
'----------------------------------------------------------
Public Sub InitText()

    On Error GoTo ErrH:

Dim mxSctsGrp       As mxSectorsGroup
Dim sSctrParentedID As String, sLvl As String

    sLvl = Me.Parent.Level

    Select Case TypeName(Me.Parent)
            
        Case "mxSectorShape"
            Me.ParentMap.SectorShapes(Me.Parent.InstanceUID).SetText    'composes its label and value parts
                
        Case "mxGeoCodedShape"
            'Me.Text = Me.Text 'N.B: GCObjects.text is initialized when adding each object to mxGCOShapes collection
            Me.TextBuiltInParent.Text = Me.Text
        
        Case "mxBackgroundShape"
            sSctrParentedID = Me.MapIDsHandler.GetIDBackGroundPseudoSectorParentedIDFromShapeID(Me.Parent.InstanceUID)
            If Me.ParentMap.SourceBackgroundShapes.Exists(sSctrParentedID) Then
                Me.Text = Me.ParentMap.SourceBackgroundShapes(sSctrParentedID).GetLabel
            Else
                Me.Text = ThisWorkbook.Maps.MapsLocalizer.GetText("PJT_DATATYPE_OBJ_LBEL_BGD", Me.ParentMap.Language) & sSctrParentedID
            End If
    
        Case "mxLegendShape"
            'Nothing
    
        Case "mxDataShapeBarChart", "mxDataShapeCircleChart", "mxDataShapePieChart" 'N.B: Defines DataShape chart title (does not apply to mxDataShapeLabel
            Me.IsTextNumeric = False
            'Groups DataShape title
            If Me.MapIDsHandler.IsGroupLevel(sLvl) Then
                Set mxSctsGrp = Me.ParentMap.SectorsGroups(Me.Parent.GroupID)
                Me.Text = mxSctsGrp.GetLabel
            'Sectors DataShape title
            Else
                sSctrParentedID = Me.Parent.SectorParentedID
                Me.Text = Me.ParentMap.Sectors(sSctrParentedID).GetLabel
            End If
            
        Case "mxDataShapeLabel"
            Select Case Me.Parent.LabelType
            Case peOBJ_MTYPES_LBLTYPE_SECTOR
                'Groups
                If Me.MapIDsHandler.IsGroupLevel(sLvl) Then
                    Set mxSctsGrp = Me.ParentMap.SectorsGroups(Me.Parent.GroupID)
                    Me.Text = mxSctsGrp.GetLabel
                'Sectors
                Else
                    sSctrParentedID = Me.Parent.SectorParentedID
                    Me.Text = Me.ParentMap.Sectors(sSctrParentedID).GetLabel
                End If
            Case peOBJ_MTYPES_LBLTYPE_STANDALONE
                Dim vVal As Variant
                Dim sDataRowKey As String
                'Sets row key in Map>Data for Groups
                If Me.MapIDsHandler.IsGroupLevel(sLvl) Then
                    Set mxSctsGrp = Me.ParentMap.SectorsGroups(Me.Parent.GroupID)
                    sDataRowKey = mxSctsGrp.PseudoDShpId
                'Sets row key in Map>Data for Sectors
                Else
                    sDataRowKey = Me.Parent.SectorSourceID
                End If
                vVal = Me.ParentMap.Data(Me.Parent.DataShapeTypeTokenID, sDataRowKey)
                If Me.ParentMap.Parent.MapsNumbersUtils.IsNotDefined(CStr(vVal)) Then
                    Me.IsTextNumeric = False
                    Me.Text = CStr(vVal)
                Else
                    Me.SetValueText CDbl(vVal)
                End If
            End Select
                                                                
        End Select

    
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapShapeText.InitText", Err.Description, Erl
    
End Sub

'----------------------------------------------------------
'-- Purpose       : Sets a value as the text : keeps the raw value, marks the text numeric and writes it
'                   formatted - decimals, percent, map language. A value shown for the first time
'                   (DigitsCount still unset) gets one decimal
'-- Prerequisites : none
'-- Invoked       : Me>InitText
'-- Args          : dblValue - the value (Map>Data holds it as a Double)
'-- N.B           : the raw value is what Me>SetNumberFormat renders from : a text written without it
'                   would show 0 at the first format change
'----------------------------------------------------------
Public Sub SetValueText(ByVal dblValue As Double)

    On Error GoTo ErrH:

    Me.Text = Me.FormatValuePart(dblValue)

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapShapeText.SetValueText", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Records a value - raw value, numeric text, decimals (one the first time) - and returns
'                   it formatted in the map language, without writing the text : a sector shape composes
'                   it with its label (mxSectorShape>SetText)
'-- Prerequisites : none
'-- Invoked       : Me>SetValueText ; mxSectorShape>SetText
'-- Args          : dblValue - the value
'-- Returns       : the formatted value
'----------------------------------------------------------
Public Function FormatValuePart(ByVal dblValue As Double) As String

    On Error GoTo ErrH:

    With Me
        .RawValue = dblValue
        .IsTextNumeric = True
        If .DigitsCount < 0 Then .DigitsCount = ciFIRSTDIGITSCOUNT
        FormatValuePart = .ParentMap.Parent.MapsNumbersUtils.FormatValue( _
                            .RawValue, .DigitsCount, .IsNumberFormatInPercent, .ParentMap.Language)
    End With

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapShapeText.FormatValuePart", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Builds and applies the number format to the text (digits then percent)
'-- Prerequisites : Me>Text is numeric
'-- Invoked       : Me>InitTextAndFormatting ; mxDataShape>SetNumberFormat ;
'                   mxMapFormatter>DisplayMapShapesText ; mxUfCtrlEventsHFormatting2>DgtsCnt,
'                   >LblPcnt
'-- Args          : iDigitsCount = digits to show ; bIsNumberFormatInPercent = percent flag
'----------------------------------------------------------
Public Sub SetNumberFormat( _
    ByVal iDigitsCount As Integer, _
    ByVal bIsNumberFormatInPercent As Boolean)

    On Error GoTo ErrH:

    If Not Me.IsTextNumeric Then Exit Sub

    With Me

'---- Updates the two real settings (both persisted, read back by ufFormatting2)
        If iDigitsCount <> .DigitsCount Then .DigitsCount = iDigitsCount
        If bIsNumberFormatInPercent <> .IsNumberFormatInPercent Then _
            .IsNumberFormatInPercent = bIsNumberFormatInPercent

'---- A sector shape composes its text (label and value paragraphs) : it re-renders it whole
        If TypeName(.Parent) = "mxSectorShape" Then
            .Parent.SetText
            Exit Sub
        End If

'---- Renders the value in the map language, from the cached raw value (never re-parses .Text)
        .Text = .ParentMap.Parent.MapsNumbersUtils.FormatValue( _
                    .RawValue, .DigitsCount, .IsNumberFormatInPercent, .ParentMap.Language)
        .DisplayText True

    End With

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapShapeText.SetNumberFormat", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Shows or hides the text on the native text object
'-- Prerequisites : Me>TextBuiltInParent is bound
'-- Invoked       : Me>ReloadFormatting, >ReloadTextAndFormatting, >SetNumberFormat ;
'                   mxDataChart>SetChartTitleVisible ; mxDataShapeLabel>RefreshText,
'                   >SetSectorLabelText ; mxMap>RelabelMap ; mxMapShape>DisplayText ; mxSectorShape>SetText
'-- Args          : bIsTextDisplayed = show the text
'----------------------------------------------------------
Public Sub DisplayText(ByVal bIsTextDisplayed As Boolean)

    On Error GoTo ErrH:

    If Me.TextBuiltInParent Is Nothing Then Exit Sub
    
    '-- Background shapes never display their label (ocean, frame, lakes, land...)
    If TypeName(Me.Parent) = "mxBackgroundShape" Then bIsTextDisplayed = False
    
    If bIsTextDisplayed Then
        Me.TextBuiltInParent.Text = Me.Text
        Me.TextVisible = True
    Else
        Me.TextBuiltInParent.Text = vbNullString
        Me.TextVisible = False
    End If
    
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapShapeText.DisplayText", Err.Description, Erl
    
End Sub

'----------------------------------------------------------
'-- Purpose       : Mirrors a text property into the MapShapes attributes table (skipped
'                   while the map is loading)
'-- Prerequisites : Me>ParentMap>MapShapes>MapShapesAttributesTable holds the target list
'-- Invoked       : Me (13 procedures)
'-- Args          : lListIndex = target list key ; vValue = value to store
'----------------------------------------------------------
Private Sub StoreProperty( _
    ByVal lListIndex As peTBL_LSKEYS_MSHPATTS, ByVal vValue As Variant)

    On Error GoTo ErrH:

    With Me.ParentMap
    If .LoadingInProgress Then Exit Sub
    .MapShapes.MapShapesAttributesTable(lListIndex, Me.Parent.InstanceUID) = vValue
    End With

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapShapeText.StoreProperty", Err.Description, Erl
    
End Sub

'----------------------------------------------------------
'-- Purpose       : Restores the text and all its formatting from the attributes table
'                   (used when loading a saved map)
'-- Prerequisites : Me>ParentMap>MapShapes>MapShapesAttributesTable holds the snapshot
'-- Invoked       : mxBackgroundShapes>AddBgShape ; mxDataChart>SetChartTitleVisible ;
'                   mxDataShapes>AddDataShape ; mxGeoCodedShapes>AddGCShape ;
'                   mxSectorShapes>AddSectorShape
'-- Args          : none
'----------------------------------------------------------
Public Sub ReloadTextAndFormatting()

    On Error GoTo ErrH:

Dim gpcTbl          As gpcTable
Dim sParentShpID    As String

    Set gpcTbl = Me.ParentMap.MapShapes.MapShapesAttributesTable
    sParentShpID = Me.Parent.InstanceUID

    Dim avRow As Variant
    avRow = gpcTbl.GetRowValues(sParentShpID)      'one row-key resolution instead of eleven single-value resolutions

    With Me
        .Text = avRow(peTBL_MSHPATTS_TEXT)
        .RawValue = avRow(peTBL_MSHPATTS_RAWVALUE)
        .TextVisible = avRow(peTBL_MSHPATTS_TEXTVISIBLE)
        FontSize = IIf(avRow(peTBL_MSHPATTS_FONTSIZE) = 0, sglDEFAULTFONTSIZE, avRow(peTBL_MSHPATTS_FONTSIZE))
        FontColor = avRow(peTBL_MSHPATTS_FONTCOLOR)
        .IsTextNumeric = avRow(peTBL_MSHPATTS_ISTEXTNUMERIC)
        .DigitsCount = avRow(peTBL_MSHPATTS_DIGITSCOUNT)
        .IsNumberFormatInPercent = avRow(peTBL_MSHPATTS_ISNUMBERFORMATINPERCENT)
        .NumberFormat = avRow(peTBL_MSHPATTS_NUMBERFORMAT)
        If Not Me.ParentMap.LoadingInProgress Then
            If TypeName(Me.Parent) = "mxDataShapeLabel" Then Me.Parent.FormatTextWrapping
            .DisplayText .TextVisible
        End If
    End With

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapShapeText.ReloadTextAndFormatting", Err.Description, Erl
    
End Sub

'----------------------------------------------------------
'-- Purpose       : On undo, re-applies from the attributes table only the requested categories.
'                   Covers the categories text-bearing shapes carry : font, text, fill, line,
'                   text visibility. Position, label content and sector visibility are added by
'                   the per-type ReloadFormatting. Runs under LoadingInProgress
'-- Prerequisites : Me>ParentMap>MapShapes>MapShapesAttributesTable holds the snapshot
'-- Invoked       : mxBackgroundShape>ReloadFormatting ; mxDataShape>ReloadFormatting ;
'                   mxGeoCodedShape>ReloadFormatting ; mxSectorShape>ReloadFormatting
'-- Args          : eCategories = bitmask of peFCT_UFRLDA_CATGRIES_OPTIONS
'----------------------------------------------------------
Public Sub ReloadFormatting(ByVal eCategories As peFCT_UFRLDA_CATGRIES_OPTIONS)

    On Error GoTo ErrH:

Dim gpcTbl          As gpcTable
Dim sParentShpID    As String

    Set gpcTbl = Me.ParentMap.MapShapes.MapShapesAttributesTable
    sParentShpID = Me.Parent.InstanceUID

    With Me
        If (eCategories And peFCT_UFRLDA_CATGRIE_FONT) <> 0 Then
            .FontSize = IIf(gpcTbl(peTBL_MSHPATTS_FONTSIZE, sParentShpID) = 0, sglDEFAULTFONTSIZE, gpcTbl(peTBL_MSHPATTS_FONTSIZE, sParentShpID))
            .FontColor = gpcTbl(peTBL_MSHPATTS_FONTCOLOR, sParentShpID)
        End If

        If (eCategories And peFCT_UFRLDA_CATGRIE_TEXT) <> 0 Then     'the format only : the text is data
            .DigitsCount = gpcTbl(peTBL_MSHPATTS_DIGITSCOUNT, sParentShpID)
            .IsNumberFormatInPercent = gpcTbl(peTBL_MSHPATTS_ISNUMBERFORMATINPERCENT, sParentShpID)
            .NumberFormat = gpcTbl(peTBL_MSHPATTS_NUMBERFORMAT, sParentShpID)
            If TypeName(Me.Parent) = "mxDataShapeLabel" Then Me.Parent.FormatTextWrapping
        End If

        If (eCategories And peFCT_UFRLDA_CATGRIE_FILL) <> 0 Then
            .FillVisible = gpcTbl(peTBL_MSHPATTS_FILLVISIBLE, sParentShpID)
            .FillColor = gpcTbl(peTBL_MSHPATTS_FILLCOLOR, sParentShpID)
        End If

        If (eCategories And peFCT_UFRLDA_CATGRIE_LINE) <> 0 Then
            .LineVisible = gpcTbl(peTBL_MSHPATTS_LINEVISIBLE, sParentShpID)
            .LineColor = gpcTbl(peTBL_MSHPATTS_LINECOLOR, sParentShpID)
        End If

        If (eCategories And peFCT_UFRLDA_CATGRIE_VISIBILITY) <> 0 Then
            .TextVisible = gpcTbl(peTBL_MSHPATTS_TEXTVISIBLE, sParentShpID)
            .DisplayText .TextVisible
        End If
    End With

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapShapeText.ReloadFormatting", Err.Description, Erl

End Sub


'----------------------------------------------------------
' Events (Class)
'----------------------------------------------------------
Private Sub Class_Initialize()
    cpDigitsCount = ciDEFAULTDIGITSCOUNT 'initializes digits count to default
    #If mxDEBUG Then
    plMapShapeTextInstances = plMapShapeTextInstances + 1
    #End If
End Sub

Private Sub Class_Terminate()
    #If mxDEBUG Then
    plMapShapeTextInstances = plMapShapeTextInstances - 1
    #End If
End Sub

