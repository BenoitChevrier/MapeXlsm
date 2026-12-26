VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "mxSectorShape"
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
' Class name    : mxSectorShape
' Hierarchy     : ThisWorkbook > mxMaps > mxMap > mxSectorShapes > mxSectorShape
' Purpose       : Wrapper for the drawn shape of a sector : implements the mxMapShape
'                 interface and adds sector-specific fill / label behaviour
' Depends on    : mxMapShape, mxSectorShapes, mxMap, mxMapIDsHandler, mxMapShapeText,
'                 mxData, gpcTable
'
'------------------------------------------------------------------------------


'--------------------------------------
' Properties (inherited)
'--------------------------------------
' InstanceUID                           String                              Read-Write  : unique ID
' ShapeUID                              String                              Read-Write  : unique instantiated SectorShape ID
' BuiltInShapeObj                       Shape                               Read-Write  : wrapper for the underlying Excel Shape
' Visible                               Boolean                             Read-Write  : wrapper for Excel Shape.Visible
' Placement                             XlPlacement                         Read-Write  : wrapper for Excel Shape.Placement
' LayerID                               String                              Read-Write  : ID of the layer the shape belongs to
' Level                                 String                              Read-Write  : sector level
' MapShapeText                          mxMapShapeText                      Read-Only   : wrapper for the text of this shape
'--------------------------------------

'--------------------------------------
' Properties (own)
'--------------------------------------
' Parent                                mxSectorShapes                      Read-Write  : parent collection
' ParentMap                             mxMap                               Read-Write  : parent map
' MapIDsHandler                         mxMapIDsHandler                     Read-Only   : map strings handler
' SectorParentedID                      String                              Read-Write  : sector long ID of the drawn shape
' SectorSourceID                        String                              Read-Only   : sector map source ID of the drawn shape
' GroupID                               String                              Read-Write  : group ID the shape belongs to
' SerialID                              String                              Read-Write  : serial ID (4 numbers for secondary sectors, 4 underscores for main sectors)
' IsMain                                Boolean                             Read-Write  : is this the sector's main shape
' ParentSectorParentedID                String                              Read-Write  : parent sector ID when level > 1
' SectorsLayerNumber                    Integer                             Read-Write  : 1 to 4 (up to 4 sector layers)
' LabelSetting                          peFCT_UFFRMT_LBLSETGS               Read-Write  : long / short label (the label part)
' IsLabelVisibleInShape                 Boolean                             Read-Write  : is the label part shown in the shape
' IsValueVisibleInShape                 Boolean                             Read-Write  : is the value part shown in the shape
' ValueFontSize                         Single                              Read-Write  : font size of the value paragraph
' ValueFontColor                        Long                                Read-Write  : font color of the value paragraph
'--------------------------------------

'--------------------------------------
' Methods (inherited)
'--------------------------------------
' Public  DisplayText                   (ByVal bDisplay As Boolean)                     : shows or hides the shape text
' Public  DisplayFill                   (ByVal bDisplay As Boolean)                     : shows or hides the fill
' Public  SetFillColor                  (ByVal lColor As Long)                          : sets the fill color
' Public  GetFillColor                  () As Long                                      : returns the fill color
' Public  DisplayLine                   (ByVal bDisplay As Boolean)                     : shows or hides the outline
' Public  SetLineColor                  (ByVal lColor As Long)                          : sets the outline color
' Public  GetLineColor                  () As Long                                      : returns the outline color
' Public  SetFontColor                  (ByVal lColor As Long)                          : sets the font color
' Public  GetFontColor                  () As Long                                      : returns the font color
' Public  SetFontSize                   (ByVal lSize As Long)                           : sets the font size
' Public  GetFontSize                   () As Long                                      : returns the font size
' Public  GetLabelFromShapeID           () As String                                    : returns the sector label for this shape
'--------------------------------------

'--------------------------------------
' Methods (own)
'--------------------------------------
' Public  SetText                       ()                                              : composes the label and value paragraphs
' Private ApplyPartFonts                ()                                              : sets each paragraph's font
' Public  ReloadFormatting              (ByVal eCategories As _
'                                       peFCT_UFRLDA_CATGRIES_OPTIONS)                  : re-applies formatting categories on undo
' Private StoreProperty                 (ByVal lListIndex As peTBL_LSKEYS_MSHPATTS, _
'                                       ByVal vValue As Variant)                        : mirrors a property into the attributes table
' Private GetText                       (ByVal sStringID As String) As String           : wrapper over MapsLocalizer.GetText
'--------------------------------------

Option Explicit

Implements mxMapShape


'---- Class instance variable
Private ciMapShape              As mxMapShape

'---- Class own properties variables
Private cpParent                As mxSectorShapes
Private cpParentMap             As mxMap
Private cpMapIDsHandler         As mxMapIDsHandler
Private cpSectorParentedID      As String
Private cpGroupID               As String
Private cpLevel                 As String
Private cpSerialID              As String
Private cpIsMain                As Boolean
Private cpPrentSectorParentedID As String
Private cpSectorsLayerNumber    As Integer
Private cpLabelSetting          As peFCT_UFFRMT_LBLSETGS
Private cpIsLabelVisibleInShape As Boolean
Private cpIsValueVisibleInShape As Boolean
Private cpValueFontSize         As Single
Private cpValueFontColor        As Long

'----- Class constants
Private Const csSCTTEXT_PARTSEPARATOR   As String = vbCr        'a paragraph : each part keeps its own font, both centred
Private Const csngSCTTEXT_DEFAULTSIZE   As Single = 8           'twin of mxMapShapeText's sglDEFAULTFONTSIZE


'----------------------------------------------------------
' Properties (inherited)
'----------------------------------------------------------

''''''''''''''
' InstanceUID
''''''''''''''
Private Property Let mxMapShape_InstanceUID(sInstanceUID As String)
    ciMapShape.InstanceUID = sInstanceUID
End Property

Private Property Get mxMapShape_InstanceUID() As String
    mxMapShape_InstanceUID = ciMapShape.InstanceUID
End Property

Public Property Let InstanceUID(sInstanceUID As String)
    mxMapShape_InstanceUID = sInstanceUID
End Property

Public Property Get InstanceUID() As String
    InstanceUID = mxMapShape_InstanceUID
End Property

''''''''''''''
' ShapeUID
''''''''''''''
Private Property Let mxMapShape_ShapeUID(sShapeUID As String)
    ciMapShape.ShapeUID = sShapeUID
End Property

Private Property Get mxMapShape_ShapeUID() As String
    mxMapShape_ShapeUID = ciMapShape.ShapeUID
End Property

Public Property Let ShapeUID(sShapeUID As String)
    mxMapShape_ShapeUID = sShapeUID
End Property

Public Property Get ShapeUID() As String
    ShapeUID = mxMapShape_ShapeUID
End Property

''''''''''''''
' BuiltInShapeObj
''''''''''''''
Private Property Set mxMapShape_BuiltInShapeObj(oShape As Shape)
    Set ciMapShape.BuiltInShapeObj = oShape
End Property

Private Property Get mxMapShape_BuiltInShapeObj() As Shape
    Set mxMapShape_BuiltInShapeObj = ciMapShape.BuiltInShapeObj
End Property

Public Property Set BuiltInShapeObj(oShape As Shape)
    Set mxMapShape_BuiltInShapeObj = oShape
End Property

Public Property Get BuiltInShapeObj() As Shape
    Set BuiltInShapeObj = mxMapShape_BuiltInShapeObj
End Property

''''''''''''''
' Visible
''''''''''''''
Private Property Let mxMapShape_Visible(bVisible As Boolean)
    ciMapShape.Visible = bVisible
End Property

Private Property Get mxMapShape_Visible() As Boolean
    mxMapShape_Visible = ciMapShape.Visible
End Property

Public Property Let Visible(bVisible As Boolean)
    mxMapShape_Visible = bVisible
End Property

Public Property Get Visible() As Boolean
    Visible = mxMapShape_Visible
End Property

''''''''''''''
' Placement
''''''''''''''
Private Property Let mxMapShape_Placement(exlPlacement As XlPlacement)
    ciMapShape.Placement = exlPlacement
End Property

Private Property Get mxMapShape_Placement() As XlPlacement
    mxMapShape_Placement = ciMapShape.Placement
End Property

Public Property Let Placement(exlPlacement As XlPlacement)
    mxMapShape_Placement = exlPlacement
End Property

Public Property Get Placement() As XlPlacement
    Placement = mxMapShape_Placement
End Property

''''''''''''''
' LayerID
''''''''''''''
Private Property Let mxMapShape_LayerID(sLayerID As String)
    ciMapShape.LayerID = sLayerID
End Property

Private Property Get mxMapShape_LayerID() As String
    mxMapShape_LayerID = ciMapShape.LayerID
End Property

Public Property Let LayerID(sLayerID As String)
    mxMapShape_LayerID = sLayerID
End Property

Public Property Get LayerID() As String
    LayerID = mxMapShape_LayerID
End Property

''''''''''''''
' Level
''''''''''''''
Private Property Let mxMapShape_Level(sLvl As String)
    ciMapShape.Level = sLvl
End Property

Private Property Get mxMapShape_Level() As String
    mxMapShape_Level = ciMapShape.Level
End Property

Public Property Let Level(sLvl As String)
    mxMapShape_Level = sLvl
End Property

Public Property Get Level() As String
    Level = mxMapShape_Level
End Property

''''''''''''''
' MapShapeText
''''''''''''''
Private Property Set mxMapShape_MapShapeText(ByVal mxMpShpTxt As mxMapShapeText)
    Set ciMapShape.MapShapeText = mxMpShpTxt
End Property

Private Property Get mxMapShape_MapShapeText() As mxMapShapeText
    Set mxMapShape_MapShapeText = ciMapShape.MapShapeText
End Property

Public Property Get MapShapeText() As mxMapShapeText
    Set MapShapeText = mxMapShape_MapShapeText
End Property

'----------------------------------------------------------
' Properties (own)
'----------------------------------------------------------

''''''''''''''
' Parent
''''''''''''''
Public Property Set Parent(NewParent As mxSectorShapes)
    If (cpParent Is Nothing) Or (NewParent Is Nothing) Then Set cpParent = NewParent
End Property

Public Property Get Parent() As mxSectorShapes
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
' SectorParentedID
''''''''''''''
Public Property Let SectorParentedID(ByVal sSctrParentedID As String)
    cpSectorParentedID = sSctrParentedID
End Property

Public Property Get SectorParentedID() As String
    SectorParentedID = cpSectorParentedID
End Property

''''''''''''''
' GroupID
''''''''''''''
Public Property Let GroupID(ByVal sGroupID As String)
    cpGroupID = sGroupID
End Property

Public Property Get GroupID() As String
    GroupID = cpGroupID
End Property

''''''''''''''
' SerialID
''''''''''''''
Public Property Let SerialID(ByVal sSerialID As String)
    cpSerialID = sSerialID
End Property

Public Property Get SerialID() As String
    SerialID = cpSerialID
End Property

''''''''''''''
' IsMain
''''''''''''''
Public Property Let IsMain(ByVal bIsMain As Boolean)
    cpIsMain = bIsMain
End Property

Public Property Get IsMain() As Boolean
    IsMain = cpIsMain
End Property

''''''''''''''
' ParentSectorParentedID
''''''''''''''
Public Property Let ParentSectorParentedID(ByVal sParentSectorParentedID As String)
    cpPrentSectorParentedID = sParentSectorParentedID
End Property

Public Property Get ParentSectorParentedID() As String
    ParentSectorParentedID = cpPrentSectorParentedID
End Property

''''''''''''''
' SectorSourceID
''''''''''''''
Public Property Get SectorSourceID() As String
    SectorSourceID = Me.ParentMap.MapIDsHandler.GetIDSourceIDFromParentedID(Me.SectorParentedID)
End Property

''''''''''''''
' SectorsLayerNumber
''''''''''''''
Public Property Let SectorsLayerNumber(ByVal iSctrsLayerNbr As Integer)
    cpSectorsLayerNumber = iSctrsLayerNbr
End Property

Public Property Get SectorsLayerNumber() As Integer
    SectorsLayerNumber = cpSectorsLayerNumber
End Property

''''''''''''''
' LabelSetting
''''''''''''''
Public Property Let LabelSetting(ByVal eLabelSetting As peFCT_UFFRMT_LBLSETGS)
    cpLabelSetting = eLabelSetting
    StoreProperty peTBL_MSHPATTS_SCTLABELSETTING, eLabelSetting     'saved : it was lost at reload
End Property

Public Property Get LabelSetting() As peFCT_UFFRMT_LBLSETGS
    LabelSetting = cpLabelSetting
End Property

''''''''''''''
' IsLabelVisibleInShape
''''''''''''''
Public Property Let IsLabelVisibleInShape(ByVal sIsLabelVisibleInShape As Boolean)
    cpIsLabelVisibleInShape = sIsLabelVisibleInShape
    StoreProperty peTBL_MSHPATTS_ISSCTLABLVISIBLE, sIsLabelVisibleInShape
End Property

Public Property Get IsLabelVisibleInShape() As Boolean
    IsLabelVisibleInShape = cpIsLabelVisibleInShape
End Property

''''''''''''''
' IsValueVisibleInShape
''''''''''''''
Public Property Let IsValueVisibleInShape(ByVal sIsValueVisibleInShape As Boolean)
    cpIsValueVisibleInShape = sIsValueVisibleInShape
    StoreProperty peTBL_MSHPATTS_ISSCTVLUEVISIBLE, sIsValueVisibleInShape
End Property

Public Property Get IsValueVisibleInShape() As Boolean
    IsValueVisibleInShape = cpIsValueVisibleInShape
End Property

''''''''''''''
' ValueFontSize / ValueFontColor : the font of the value paragraph (the label's is the MapShapeText font)
''''''''''''''
Public Property Let ValueFontSize(ByVal sglSize As Single)
    cpValueFontSize = sglSize
    StoreProperty peTBL_MSHPATTS_SCTVALUEFONTSIZE, sglSize
    If Not Me.ParentMap.LoadingInProgress Then ApplyPartFonts
End Property

Public Property Get ValueFontSize() As Single
    ValueFontSize = cpValueFontSize
End Property

Public Property Let ValueFontColor(ByVal lColor As Long)
    cpValueFontColor = lColor
    StoreProperty peTBL_MSHPATTS_SCTVALUEFONTCOLOR, lColor
    If Not Me.ParentMap.LoadingInProgress Then ApplyPartFonts
End Property

Public Property Get ValueFontColor() As Long
    ValueFontColor = cpValueFontColor
End Property


'----------------------------------------------------------
' Methods (inherited)
'----------------------------------------------------------

'--------------------------
' Text
'--------------------------
Private Sub mxMapShape_DisplayText(ByVal bDisplay As Boolean)
    ciMapShape.DisplayText bDisplay
End Sub

'----------------------------------------------------------
'-- Purpose       : Shows or hides the sector's text, centered in the shape
'-- Prerequisites : none
'-- Invoked       : Me>SetText
'-- Args          : bDisplay - True shows the text
'-- N.B           : the margins are a workaround : they center the text in the shape
'----------------------------------------------------------
Public Sub DisplayText(ByVal bDisplay As Boolean)
    mxMapShape_DisplayText bDisplay
    'N.B: workaround for displaying text centered in shape
    With Me.BuiltInShapeObj
    With .TextFrame2
    .MarginTop = Me.BuiltInShapeObj.Height
    .MarginLeft = Me.BuiltInShapeObj.Width
    .MarginBottom = 0
    .MarginRight = 0
    .VerticalAnchor = msoAnchorMiddle
    .HorizontalAnchor = msoAnchorCenter
    .WordWrap = msoFalse
    .TextRange.ParagraphFormat.Alignment = msoAlignCenter   'the two lines centred on each other
    End With
    '-- "allow text to overflow shape" : the text lives outside the zero-size box
    With .TextFrame
    .HorizontalOverflow = xlOartHorizontalOverflowOverflow
    .VerticalOverflow = xlOartVerticalOverflowOverflow
    End With
    End With
End Sub

'--------------------------
' Fill
'--------------------------

Private Sub mxMapShape_DisplayFill(ByVal bDisplay As Boolean)
    ciMapShape.DisplayFill bDisplay
End Sub
Public Sub DisplayFill(ByVal bDisplay As Boolean)
    mxMapShape_DisplayFill bDisplay
End Sub

Public Sub mxMapShape_SetFillColor(ByVal lColor As Long)
    ciMapShape.SetFillColor lColor
End Sub
Public Sub SetFillColor(ByVal lColor As Long)
    mxMapShape_SetFillColor lColor
End Sub

Private Function mxMapShape_GetFillColor() As Long
    mxMapShape_GetFillColor = ciMapShape.GetFillColor
End Function
Public Function GetFillColor() As Long
    GetFillColor = mxMapShape_GetFillColor
End Function

'--------------------------
' Line
'--------------------------
Private Sub mxMapShape_DisplayLine(ByVal bDisplay As Boolean)
    ciMapShape.DisplayLine bDisplay
End Sub
Public Sub DisplayLine(ByVal bDisplay As Boolean)
    mxMapShape_DisplayLine bDisplay
End Sub

Private Sub mxMapShape_SetLineColor(ByVal lColor As Long)
    ciMapShape.SetLineColor lColor
End Sub
Public Sub SetLineColor(ByVal lColor As Long)
    mxMapShape_SetLineColor lColor
End Sub

Private Function mxMapShape_GetLineColor() As Long
    mxMapShape_GetLineColor = ciMapShape.GetLineColor
End Function
Public Function GetLineColor() As Long
    GetLineColor = mxMapShape_GetLineColor
End Function

'--------------------------
' Font
'--------------------------
Private Sub mxMapShape_SetFontColor(ByVal lColor As Long)
    ciMapShape.SetFontColor lColor
End Sub
Public Sub SetFontColor(ByVal lColor As Long)
    mxMapShape_SetFontColor lColor          'the whole text, through MapShapeText - the label's font
    ApplyPartFonts                          'the value paragraph gets its own back
End Sub

Private Function mxMapShape_GetFontColor() As Long
    mxMapShape_GetFontColor = ciMapShape.GetFontColor
End Function
Public Function GetFontColor() As Long
    GetFontColor = mxMapShape_GetFontColor
End Function

Private Sub mxMapShape_SetFontSize(ByVal lSize As Long)
    ciMapShape.SetFontSize lSize
End Sub
Public Sub SetFontSize(ByVal lSize As Long)
    mxMapShape_SetFontSize lSize            'the whole text, through MapShapeText - the label's font
    ApplyPartFonts                          'the value paragraph gets its own back
End Sub

Private Function mxMapShape_GetFontSize() As Long
    mxMapShape_GetFontSize = ciMapShape.GetFontSize
End Function
Public Function GetFontSize() As Long
    GetFontSize = mxMapShape_GetFontSize
End Function

'--------------------------
' Label
'--------------------------
Private Function mxMapShape_GetLabelFromShapeID() As String
    'Prototype
End Function
Public Function GetLabelFromShapeID() As String
    'TOIMPROVE(feat.): handle the case of group pseudo-sectors?
    GetLabelFromShapeID = Me.ParentMap.Sectors(Me.SectorParentedID).GetLabel
End Function


'----------------------------------------------------------
'-- Purpose       : Composes the shape text from its two parts : the label (long or short, Me>LabelSetting)
'                   then the value, one paragraph each, as the flags say
'-- Prerequisites : Me>MapShapeText is set
'-- Invoked       : mxMapShapeText>InitText, >SetNumberFormat ; mxMap>ApplyDataToMap ;
'                   mxUfCtrlEventsHFormatting2>ApplySectorTextPart, >LongLbl, >ShrtLbl
'-- Args          : none
'-- N.B           : the label and the value, no priority : "FRA", then "3,14". The label part follows the
'                   Sectors page, the value part the Colors page, each with its own font
'-- N.B           : the value goes through mxMapShapeText>FormatValuePart (raw value, format) ; the text
'                   is numeric only while a value is shown, a hidden value left numeric would come back as
'                   "0,000..." on the secondary shapes
'----------------------------------------------------------
Public Sub SetText()

    On Error GoTo ErrH:

Dim vValue      As Variant
Dim sLabel      As String, sValue As String

    With Me.MapShapeText

    '-- the label part
        If Me.IsLabelVisibleInShape Then
            If Me.LabelSetting = peFCT_UFFRMT_LBLSETG_SHORTLBL Then
                sLabel = Me.ParentMap.Sectors(Me.SectorParentedID).GetLabel(peFCT_UFFRMT_LBLSETG_SHORTLBL)
            Else
                sLabel = Me.ParentMap.Sectors(Me.SectorParentedID).GetLabel(peFCT_UFFRMT_LBLSETG_LONGLBL)
            End If
        End If

    '-- the value part
        .IsTextNumeric = False
        If Me.IsValueVisibleInShape Then
            vValue = Me.ParentMap.Data( _
                            Me.MapIDsHandler.SetSuffix(peSector, peColor, _
                                                        peDataObjType, _
                                                        Me.MapIDsHandler.MakeTwoDigitsSerial(Me.SectorsLayerNumber)), _
                            Me.SectorSourceID)
            If Me.ParentMap.Parent.MapsNumbersUtils.IsNotDefined(CStr(vValue)) Then
                sValue = CStr(vValue)
            Else
                sValue = .FormatValuePart(CDbl(vValue))         'sets IsTextNumeric
            End If
        End If

    '-- one paragraph each
        If Len(sLabel) > 0 And Len(sValue) > 0 Then
            .Text = sLabel & csSCTTEXT_PARTSEPARATOR & sValue
        Else
            .Text = sLabel & sValue
        End If

    End With

    '-- the sector's own DisplayText : it writes the text and centres it in the shape (the margins
    '   workaround) - MapShapeText>DisplayText alone left it in the frame's corner, out of sight
    Me.DisplayText True
    ApplyPartFonts

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxSectorShape.SetText", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Gives each paragraph of the text its font : the label paragraph the MapShapeText font
'                   (Sectors page), the value paragraph Me>ValueFontSize / >ValueFontColor (Colors page)
'-- Prerequisites : the text is written on the shape (Me>SetText)
'-- Invoked       : Me>SetText, >SetFontColor, >SetFontSize, >ValueFontColor, >ValueFontSize, >ReloadFormatting
'-- Args          : none
'-- N.B           : a size never set reads 0 : the default (8) then
'----------------------------------------------------------
Private Sub ApplyPartFonts()

    On Error GoTo ErrH:

Dim oRng        As Object      'TextRange2
Dim sglSize     As Single
Dim bLabel      As Boolean, bValue As Boolean

    If Len(Me.MapShapeText.Text) = 0 Then Exit Sub
    Set oRng = Me.BuiltInShapeObj.TextFrame2.TextRange
    bValue = Me.IsValueVisibleInShape
    bLabel = Me.IsLabelVisibleInShape And (oRng.Paragraphs.Count > 1 Or Not bValue)

    If bLabel Then
        sglSize = Me.MapShapeText.FontSize
        If sglSize < 1 Then sglSize = csngSCTTEXT_DEFAULTSIZE
        With oRng.Paragraphs(1).Font
            .Size = sglSize
            .Fill.ForeColor.RGB = Me.MapShapeText.FontColor
        End With
    End If
    If bValue Then
        sglSize = Me.ValueFontSize
        If sglSize < 1 Then sglSize = csngSCTTEXT_DEFAULTSIZE
        With oRng.Paragraphs(oRng.Paragraphs.Count).Font
            .Size = sglSize
            .Fill.ForeColor.RGB = Me.ValueFontColor
        End With
    End If

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxSectorShape.ApplyPartFonts", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : On undo, re-applies the requested formatting categories to the sector shape :
'                   text-bearing ones through its text object, plus label / value visibility
'-- Prerequisites : Me>ParentMap>MapShapes>MapShapesAttributesTable holds the snapshot
'-- Invoked       : mxMapShapes>RestoreFormattingSnapshot
'-- Args          : eCategories = bitmask of peFCT_UFRLDA_CATGRIES_OPTIONS
'----------------------------------------------------------
Public Sub ReloadFormatting(ByVal eCategories As peFCT_UFRLDA_CATGRIES_OPTIONS)

    On Error GoTo ErrH:

Dim gpcTbl          As gpcTable

    Me.MapShapeText.ReloadFormatting eCategories

    Set gpcTbl = Me.ParentMap.MapShapes.MapShapesAttributesTable
    If (eCategories And peFCT_UFRLDA_CATGRIE_VISIBILITY) <> 0 Then
        With Me
            .IsLabelVisibleInShape = gpcTbl(peTBL_MSHPATTS_ISSCTLABLVISIBLE, .InstanceUID)
            .IsValueVisibleInShape = gpcTbl(peTBL_MSHPATTS_ISSCTVLUEVISIBLE, .InstanceUID)
        End With
    End If
    If (eCategories And peFCT_UFRLDA_CATGRIE_TEXT) <> 0 Then _
        Me.LabelSetting = gpcTbl(peTBL_MSHPATTS_SCTLABELSETTING, Me.InstanceUID)
    If (eCategories And peFCT_UFRLDA_CATGRIE_FONT) <> 0 Then
        cpValueFontSize = gpcTbl(peTBL_MSHPATTS_SCTVALUEFONTSIZE, Me.InstanceUID)
        cpValueFontColor = gpcTbl(peTBL_MSHPATTS_SCTVALUEFONTCOLOR, Me.InstanceUID)
        ApplyPartFonts                      'the whole-text font above is the label's
    End If

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxSectorShape.ReloadFormatting", Err.Description, Erl

End Sub


'--------------------------
' Class helpers
'--------------------------

'----------------------------------------------------------
'-- Purpose       : Mirrors a SectorShape property into the MapShapes attributes table
'-- Prerequisites : Me>ParentMap>MapShapes>MapShapesAttributesTable holds the target list
'-- Invoked       : Me>IsLabelVisibleInShape, >IsValueVisibleInShape, >LabelSetting, >ValueFontColor,
'                   >ValueFontSize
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
    fmodErrors_RaiseError Err.Number, Err.Source, "mxSectorShape.StoreProperty", Err.Description, Erl
    
End Sub


'----------------------------------------------------------
' Events (Class)
'----------------------------------------------------------

Private Sub Class_Initialize()
    #If mxDEBUG Then
    plSectorShapeInstances = plSectorShapeInstances + 1
    #End If
    Set ciMapShape = New mxMapShape
    'N.B: mxMapShapeText is initialized at mxMapShape initialization
End Sub

Private Sub Class_Terminate()
    #If mxDEBUG Then
    plSectorShapeInstances = plSectorShapeInstances - 1
    #End If
End Sub



