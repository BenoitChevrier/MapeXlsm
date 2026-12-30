VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "mxMapShape"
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
' Class name    : mxMapShape
' Hierarchy     : ThisWorkbook > mxMaps > mxMap > mxMapShapes > mxMapShape     [classified: interface]
' Purpose       : Common properties and methods of every map shape.
'                 Used both as the Implements contract and as the shared delegate held by each shape.
'                 Classes implementing mxMapShape :
'                  > mxBackgroundShape
'                  > mxDataShape (and its own implementers : mxDataShapeXChart, mxDataShapeLabel)
'                  > mxGeoCodedShape
'                  > mxLegendShape
'                  > mxSectorShape
' Depends on    : mxMapShapeText
'
'------------------------------------------------------------------------------


'--------------------------------------
' Properties
'--------------------------------------
' InstanceUID                           String                              Read-Write  : unique ID
' ShapeUID                              String                              Read-Write  : unique instantiated shape ID
' BuiltInShapeObj                       Shape                               Read-Write  : the underlying Excel Shape
' Placement                             XlPlacement                         Read-Write  : wraps Excel Shape.Placement
' Visible                               Boolean                             Read-Write  : wraps Excel Shape.Visible
' LayerID                               String                              Read-Write  : ID of the layer the shape belongs to
' Level                                 String                              Read-Write  : shape level
' MapShapeText                          mxMapShapeText                      Read-Write  : the shape's text object
'--------------------------------------

'--------------------------------------
' Methods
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
' Public  SetFontSize                   (ByVal lFontSize As Long)                       : sets the font size
' Public  GetFontSize                   () As Long                                      : returns the font size
' Public  GetLabelFromShapeID           () As String                                    : returns the shape label (prototype, overridden per type)
'--------------------------------------


Option Explicit

'---- Class properties variables
Private cpInstanceUID       As String
Private cpShapeUID          As String

Private cpBuiltInShapeObj   As Shape

Private cpPlacement         As XlPlacement
Private cpVisible           As Boolean

Private cpLayerID           As String
Private cpLevel             As String

Private cpMapShapeText      As mxMapShapeText


'----------------------------------------------------------
' Properties
'----------------------------------------------------------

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
' ShapeUID
''''''''''''''
Public Property Let ShapeUID(sShapeUID As String)
    cpShapeUID = sShapeUID
End Property

Public Property Get ShapeUID() As String
    ShapeUID = cpShapeUID
End Property

''''''''''''''
' BuiltInShapeObj
''''''''''''''
Public Property Set BuiltInShapeObj(oShape As Shape)
    Set cpBuiltInShapeObj = oShape
End Property

Public Property Get BuiltInShapeObj() As Shape
    Set BuiltInShapeObj = cpBuiltInShapeObj
End Property

''''''''''''''
' Placement
''''''''''''''
Public Property Let Placement(exlPlacement As XlPlacement)
    cpPlacement = exlPlacement
    If Me.BuiltInShapeObj.Placement <> cpPlacement Then Me.BuiltInShapeObj.Placement = cpPlacement
End Property

Public Property Get Placement() As XlPlacement
    Placement = cpPlacement
End Property

''''''''''''''
' Visible
''''''''''''''
Public Property Let Visible(bVisible As Boolean)
    cpVisible = bVisible
    If Me.BuiltInShapeObj.Visible <> cpVisible Then Me.BuiltInShapeObj.Visible = cpVisible
End Property

Public Property Get Visible() As Boolean
    Visible = cpVisible
End Property

''''''''''''''
' LayerID
''''''''''''''
Public Property Let LayerID(sLayerID As String)
    cpLayerID = sLayerID
End Property

Public Property Get LayerID() As String
    LayerID = cpLayerID
End Property

''''''''''''''
' Level
''''''''''''''
Public Property Let Level(sLvl As String)
    cpLevel = sLvl
End Property

Public Property Get Level() As String
    Level = cpLevel
End Property

''''''''''''''
' MapShapeText
''''''''''''''
Public Property Set MapShapeText(ByVal mxMpShpTxt As mxMapShapeText)
    Set cpMapShapeText = mxMpShpTxt
End Property

Public Property Get MapShapeText() As mxMapShapeText
    Set MapShapeText = cpMapShapeText
End Property


'----------------------------------------------------------
' Methods
'----------------------------------------------------------

'----------------------------------------------------------
'-- Purpose       : Hides/Displays MapShape Text
'-- Prerequisites : MapShapeText
'-- Invoked       : mxBackgroundShape>mxMapShape_DisplayText ; mxDataShape>mxMapShape_DisplayText ;
'                   mxGeoCodedShape>mxMapShape_DisplayText ; mxSectorShape>mxMapShape_DisplayText
'-- Args          : bDisplay = show the text
'----------------------------------------------------------
Public Sub DisplayText(ByVal bDisplay As Boolean)
    
    On Error GoTo ErrH:
    
    Me.MapShapeText.DisplayText bDisplay
    
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapShape.DisplayText", Err.Description, Erl

End Sub
'----------------------------------------------------------
'-- Purpose       : Hides/Displays MapShape Fill
'-- Prerequisites : BuiltInShapeObj
'-- Invoked       : mxBackgroundShape>mxMapShape_DisplayFill ; mxDataShape>mxMapShape_DisplayFill ;
'                   mxGeoCodedShape>mxMapShape_DisplayFill ; mxLegendShape>mxMapShape_DisplayFill ;
'                   mxSectorShape>mxMapShape_DisplayFill
'-- Args          : is fill displayed
'----------------------------------------------------------
Public Sub DisplayFill(ByVal bDisplay As Boolean)
    
    On Error GoTo ErrH:
    
    Me.BuiltInShapeObj.Fill.Visible = bDisplay
    
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapShape.DisplayFill", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Sets MapShape Fill Color
'-- Prerequisites : BuiltInShapeObj
'-- Invoked       : mxBackgroundShape>mxMapShape_SetFillColor ; mxDataShape>mxMapShape_SetFillColor
'                   ; mxGeoCodedShape>mxMapShape_SetFillColor ;
'                   mxLegendShape>mxMapShape_SetFillColor ; mxSectorShape>mxMapShape_SetFillColor
'-- Args          : target fill color
'----------------------------------------------------------
Public Sub SetFillColor(ByVal lColor As Long)

    On Error GoTo ErrH:

    With Me.BuiltInShapeObj.Fill
        .ForeColor.RGB = lColor
        .Visible = msoTrue
    End With

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapShape.SetFillColor", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Gets MapShape Fill Color
'-- Prerequisites : BuiltInShapeObj
'-- Invoked       : mxBackgroundShape>mxMapShape_GetFillColor ; mxDataShape>mxMapShape_GetFillColor
'                   ; mxGeoCodedShape>mxMapShape_GetFillColor ;
'                   mxLegendShape>mxMapShape_GetFillColor ; mxSectorShape>mxMapShape_GetFillColor
'-- Returns       : fill color as long
'----------------------------------------------------------
Public Function GetFillColor() As Long

    On Error GoTo ErrH:
    
    GetFillColor = Me.BuiltInShapeObj.Fill.ForeColor.RGB
    
    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapShape.GetFillColor", Err.Description, Erl

End Function


'----------------------------------------------------------
'-- Purpose       : Hides/Displays MapShape Line
'-- Prerequisites : BuiltInShapeObj
'-- Invoked       : mxBackgroundShape>mxMapShape_DisplayLine ; mxDataShape>mxMapShape_DisplayLine ;
'                   mxGeoCodedShape>mxMapShape_DisplayLine ; mxLegendShape>mxMapShape_DisplayLine ;
'                   mxSectorShape>mxMapShape_DisplayLine
'-- Args          : is line displayed
'----------------------------------------------------------
Public Sub DisplayLine(ByVal bDisplay As Boolean)

    On Error GoTo ErrH:
    
    Me.BuiltInShapeObj.Line.Visible = bDisplay
    
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapShape.DisplayLine", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Sets MapShape Line Color
'-- Prerequisites : BuiltInShapeObj
'-- Invoked       : mxBackgroundShape>mxMapShape_SetLineColor ; mxDataShape>mxMapShape_SetLineColor
'                   ; mxGeoCodedShape>mxMapShape_SetLineColor ;
'                   mxLegendShape>mxMapShape_SetLineColor ; mxSectorShape>mxMapShape_SetLineColor
'-- Args          : target line color
'----------------------------------------------------------
Public Sub SetLineColor(ByVal lColor As Long)

    On Error GoTo ErrH:

    With Me.BuiltInShapeObj.Line
        .ForeColor.RGB = lColor
        .Visible = msoTrue
        .Weight = 0.005
    End With

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapShape.SetLineColor", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Gets MapShape Line Color
'-- Prerequisites : BuiltInShapeObj
'-- Invoked       : mxBackgroundShape>mxMapShape_GetLineColor ; mxDataShape>mxMapShape_GetLineColor
'                   ; mxGeoCodedShape>mxMapShape_GetLineColor ;
'                   mxLegendShape>mxMapShape_GetLineColor ; mxSectorShape>mxMapShape_GetLineColor
'-- Returns       : line color as long
'----------------------------------------------------------
Public Function GetLineColor() As Long

    On Error GoTo ErrH:
    
    GetLineColor = Me.BuiltInShapeObj.Line.ForeColor.RGB
    
    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapShape.GetLineColor", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Sets font color
'-- Prerequisites : MapShapeText
'-- Invoked       : mxBackgroundShape>mxMapShape_SetFontColor ; mxDataShape>mxMapShape_SetFontColor
'                   ; mxGeoCodedShape>mxMapShape_SetFontColor ;
'                   mxLegendShape>mxMapShape_SetFontColor ; mxSectorShape>mxMapShape_SetFontColor
'-- Args          : target font color
'----------------------------------------------------------
Public Sub SetFontColor(ByVal lColor As Long)
    
    On Error GoTo ErrH:
    
    Me.MapShapeText.FontColor = lColor
    
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapShape.SetFontColor", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Gets font color
'-- Prerequisites : MapShapeText
'-- Invoked       : mxBackgroundShape>mxMapShape_GetFontColor ; mxDataShape>mxMapShape_GetFontColor
'                   ; mxGeoCodedShape>mxMapShape_GetFontColor ;
'                   mxLegendShape>mxMapShape_GetFontColor ; mxSectorShape>mxMapShape_GetFontColor
'-- Returns       : font color as long
'----------------------------------------------------------
Public Function GetFontColor() As Long
    
    On Error GoTo ErrH:
    
    GetFontColor = Me.MapShapeText.FontColor
    
    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapShape.GetFontColor", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Sets text font size
'-- Prerequisites : MapShapeText
'-- Invoked       : mxBackgroundShape>mxMapShape_SetFontSize ; mxDataShape>mxMapShape_SetFontSize ;
'                   mxGeoCodedShape>mxMapShape_SetFontSize ; mxLegendShape>mxMapShape_SetFontSize ;
'                   mxSectorShape>mxMapShape_SetFontSize
'-- Args          : target font size
'----------------------------------------------------------
Public Sub SetFontSize(ByVal lFontSize As Long)
    
    On Error GoTo ErrH:

    Me.MapShapeText.FontSize = lFontSize
    
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapShape.SetFontSize", Err.Description, Erl
    
End Sub

'----------------------------------------------------------
'-- Purpose       : Gets font size
'-- Prerequisites : MapShapeText
'-- Invoked       : mxBackgroundShape>mxMapShape_GetFontSize ; mxDataShape>mxMapShape_GetFontSize ;
'                   mxGeoCodedShape>mxMapShape_GetFontSize ; mxLegendShape>mxMapShape_GetFontSize ;
'                   mxSectorShape>mxMapShape_GetFontSize
'-- Returns       : font size as long
'----------------------------------------------------------
Public Function GetFontSize() As Long
    
    On Error GoTo ErrH:
    
    GetFontSize = Me.MapShapeText.FontSize
    
    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapShape.GetFontSize", Err.Description, Erl
    
End Function

'----------------------------------------------------------
'-- Purpose       : Gets MapShape Label from UID
'-- Prerequisites : MapShapeText
'-- Invoked       : via implementing classes' mxMapShape_GetLabelFromShapeID delegators
'-- Returns       : shape label
'----------------------------------------------------------
Public Function GetLabelFromShapeID() As String
    'Prototype
End Function


'----------------------------------------------------------
' Events (Class)
'----------------------------------------------------------
Private Sub Class_Initialize()
    #If mxDEBUG Then
    plMapShapeCoreInstances = plMapShapeCoreInstances + 1
    #End If
    Set cpMapShapeText = New mxMapShapeText
End Sub

Private Sub Class_Terminate()
    #If mxDEBUG Then
    plMapShapeCoreInstances = plMapShapeCoreInstances - 1
    #End If
End Sub
