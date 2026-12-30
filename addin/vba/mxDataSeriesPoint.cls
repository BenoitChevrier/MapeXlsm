VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "mxDataSeriesPoint"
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
' Class name    : mxDataSeriesPoint
' Hierarchy     : ThisWorkbook > mxMaps > mxMap > mxDataShapes > mxDataShape > mxDataChart > mxDataSeriesCollection > mxDataSeries > mxDataSeriesPoints > mxDataSeriesPoint
' Purpose       : Wrapper for one Excel chart Point (its fill and line)
' Depends on    : mxMap, mxMapIDsHandler, mxDataSeriesPoints
'
'------------------------------------------------------------------------------


'--------------------------------------
' Properties
'--------------------------------------
' Parent                                mxDataSeriesPoints                  Read-Write  : parent collection
' ParentMap                             mxMap                               Read-Write  : also wires MapIDsHandler
' MapIDsHandler                         mxMapIDsHandler                     Read-Only   : set through ParentMap
' BuiltInObject                         Point                               Read-Write  : the underlying Excel Point
' InstanceUID                           String                              Read-Write  : unique ID (= its token ID)
' LineVisible                           Boolean                             Read-Write  : wraps the Point line visibility
' LineColor                             Long                                Read-Write  : wraps the Point line color
' LineTransparency                      Single                              Write-Only  : writes the Point line transparency
' FillVisible                           Boolean                             Read-Write  : wraps the Point fill visibility
' FillColor                             Long                                Read-Write  : wraps the Point fill color
' FillTransparency                      Single                              Write-Only  : writes the Point fill transparency
'--------------------------------------

Option Explicit

'----- Class properties variables
Private cpParent                        As mxDataSeriesPoints
Private cpParentMap                     As mxMap
Private cpMapIDsHandler                 As mxMapIDsHandler
Private cpBuiltInObject                 As Point
Private cpInstanceUID                   As String
Private cpLineVisible                   As Boolean
Private cpLineColor                     As Long
Private cpFillVisible                   As Boolean
Private cpFillColor                     As Long


'----------------------------------------------------------
' Properties
'----------------------------------------------------------

''''''''''''''
' Parent
''''''''''''''
Public Property Set Parent(ByVal oParent As mxDataSeriesPoints)
    Set cpParent = oParent
End Property

Public Property Get Parent() As mxDataSeriesPoints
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
' BuiltInObject
''''''''''''''
Public Property Set BuiltInObject(ByVal oXlPoint As Point)
    Set cpBuiltInObject = oXlPoint
End Property

Public Property Get BuiltInObject() As Point
    Set BuiltInObject = cpBuiltInObject
End Property

''''''''''''''
' InstanceUID
''''''''''''''
Public Property Let InstanceUID(ByVal sUID As String)
    cpInstanceUID = sUID
End Property

Public Property Get InstanceUID() As String
    InstanceUID = cpInstanceUID
End Property

''''''''''''''
' LineVisible
''''''''''''''
Public Property Let LineVisible(ByVal bLineVisible As Boolean)
    cpLineVisible = bLineVisible
    Me.BuiltInObject.Format.Line.Visible = bLineVisible
End Property

Public Property Get LineVisible() As Boolean
    LineVisible = cpLineVisible
End Property

''''''''''''''
' LineColor
''''''''''''''
Public Property Let LineColor(ByVal lLineColor As Long)
    cpLineColor = lLineColor
    Me.BuiltInObject.Format.Line.ForeColor.RGB = lLineColor
End Property

Public Property Get LineColor() As Long
    LineColor = cpLineColor
End Property

''''''''''''''
' LineTransparency
''''''''''''''
'N.B: write-only : read back from Excel by the color dialog, never held here (a read per point at each load)
Public Property Let LineTransparency(ByVal sglLineTransparency As Single)
    Me.BuiltInObject.Format.Line.Transparency = sglLineTransparency
End Property

''''''''''''''
' FillVisible
''''''''''''''
Public Property Let FillVisible(ByVal bFillVisible As Boolean)
    cpFillVisible = bFillVisible
    Me.BuiltInObject.Format.Fill.Visible = bFillVisible
End Property

Public Property Get FillVisible() As Boolean
    FillVisible = cpFillVisible
End Property

''''''''''''''
' FillColor
''''''''''''''
Public Property Let FillColor(ByVal lFillColor As Long)
    cpFillColor = lFillColor
    Me.BuiltInObject.Format.Fill.ForeColor.RGB = lFillColor
End Property

Public Property Get FillColor() As Long
    FillColor = cpFillColor
End Property

''''''''''''''
' FillTransparency
''''''''''''''
'N.B: write-only : read back from Excel by the color dialog, never held here (a read per point at each load)
Public Property Let FillTransparency(ByVal sglFillTransparency As Single)
    Me.BuiltInObject.Format.Fill.Transparency = sglFillTransparency
End Property


'----------------------------------------------------------
' Events (Class)
'----------------------------------------------------------
Private Sub Class_Initialize()
    #If mxDEBUG Then
    plDataSeriesPointInstances = plDataSeriesPointInstances + 1
    #End If
End Sub

Private Sub Class_Terminate()
    #If mxDEBUG Then
    plDataSeriesPointInstances = plDataSeriesPointInstances - 1
    #End If
End Sub
