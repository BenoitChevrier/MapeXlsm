VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "mxDataSeriesPoints"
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
' Class name    : mxDataSeriesPoints
' Hierarchy     : ThisWorkbook > mxMaps > mxMap > mxDataShapes > mxDataShape > mxDataChart > mxDataSeriesCollection > mxDataSeries > mxDataSeriesPoints
' Purpose       : Collection of mxDataSeriesPoint objects (the points of a data series)
' Depends on    : mxDataSeries, mxDataSeriesPoint, mxMap, mxMapIDsHandler
'
'------------------------------------------------------------------------------


'--------------------------------------
' Properties
'--------------------------------------
' Count                                 Long                                Read-Only   : points count
' NewEnum                               IUnknown                            Read-Only   : enumerator for For Each (hidden member)
' Item                                  mxDataSeriesPoint                   Read-Only   : by index or InstanceUID (default member)
' Parent                                mxDataSeries                        Read-Write  : parent series
' ParentMap                             mxMap                               Read-Write  : also wires MapIDsHandler
' MapIDsHandler                         mxMapIDsHandler                     Read-Only   : set through ParentMap
' BuiltInObject                         Points                              Read-Write  : the underlying Excel Points collection
'--------------------------------------

'--------------------------------------
' Methods
'--------------------------------------
' Public  PopulateCollection            (ByRef cPointNameToTokenID As Collection)       : builds the points from the built-in series
' Public  Remove                        (ByVal vIndexOrInstanceUID As Variant)          : removes one point from the collection
' Public  Clear                         ()                                              : empties the collection
' Public  Exists                        (ByVal sKey As String) As Boolean               : True when the key is registered
'--------------------------------------

Option Explicit

'----- Class instance variable
Private ciDataSeriesPoints              As Collection

'----- Class properties variables
Private cpParent                        As mxDataSeries
Private cpParentMap                     As mxMap
Private cpMapIDsHandler                 As mxMapIDsHandler
Private cpBuiltInObject                 As Points


'----------------------------------------------------------
' Properties
'----------------------------------------------------------

Public Property Get Count() As Long
    Count = ciDataSeriesPoints.Count
End Property

Public Property Get NewEnum() As IUnknown
Attribute NewEnum.VB_UserMemId = -4
    Set NewEnum = ciDataSeriesPoints.[_NewEnum]
End Property

Public Property Get Item(ByVal vIndexOrInstanceUID As Variant) As mxDataSeriesPoint
Attribute Item.VB_UserMemId = 0
    Set Item = ciDataSeriesPoints.Item(vIndexOrInstanceUID)
End Property

''''''''''''''
' Parent
''''''''''''''
Public Property Set Parent(ByVal oParent As mxDataSeries)
    Set cpParent = oParent
End Property

Public Property Get Parent() As mxDataSeries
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
Public Property Set BuiltInObject(ByVal oXlPoints As Points)
    Set cpBuiltInObject = oXlPoints
End Property

Public Property Get BuiltInObject() As Points
    Set BuiltInObject = cpBuiltInObject
End Property


'----------------------------------------------------------
' Methods
'----------------------------------------------------------

'----------------------------------------------------------
'-- Purpose       : Builds one mxDataSeriesPoint per built-in point, copying its fill / line
'                   state and keying it by its token ID
'-- Prerequisites : Me>BuiltInObject is set
'-- Invoked       : mxDataSeriesCollection>AddMxDataSeries
'-- Args          : cPointNameToTokenID = point-name to token-ID pairs
'----------------------------------------------------------
Public Sub PopulateCollection(ByRef cPointNameToTokenID As Collection)

    On Error GoTo ErrH:

Dim oPt As Point
Dim mxDSPoint As mxDataSeriesPoint

    For Each oPt In Me.BuiltInObject
        Set mxDSPoint = New mxDataSeriesPoint
        With mxDSPoint
        Set .Parent = Me
        Set .ParentMap = Me.ParentMap
        Set .BuiltInObject = oPt
        .InstanceUID = cPointNameToTokenID(oPt.Name)
        .FillColor = oPt.Format.Fill.ForeColor.RGB
        .FillVisible = oPt.Format.Fill.Visible
        .LineColor = oPt.Format.Line.ForeColor.RGB
        .LineVisible = oPt.Format.Line.Visible
        ciDataSeriesPoints.Add mxDSPoint, .InstanceUID
        End With
    Next
    
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataSeriesPoints.PopulateCollection", Err.Description, Erl

End Sub


'----------------------------------------------------------
'-- Purpose       : Unparents and removes one point from the collection
'-- Prerequisites : the point exists (fail-loud otherwise)
'-- Invoked       : none (collection protocol, no live caller)
'-- Args          : vIndexOrInstanceUID = index or key of the point
'----------------------------------------------------------
Public Sub Remove(ByVal vIndexOrInstanceUID As Variant)
    
    On Error GoTo ErrH:
    
    Set Item(vIndexOrInstanceUID).Parent = Nothing
    Set Item(vIndexOrInstanceUID).ParentMap = Nothing   'aligned on Clear : Parent alone leaves the map pinned
    ciDataSeriesPoints.Remove vIndexOrInstanceUID
    
    Exit Sub
ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataSeriesPoints.Remove", Err.Description, Erl
    
End Sub


'----------------------------------------------------------
'-- Purpose       : Unparents every point and resets the collection
'-- Prerequisites : none
'-- Invoked       : mxDataSeries>ReleaseSeries
'-- Args          : none
'----------------------------------------------------------
Public Sub Clear()
   
    On Error GoTo ErrH:
   
Dim mxDataSeriesPoint As mxDataSeriesPoint
    
    For Each mxDataSeriesPoint In ciDataSeriesPoints
        Set mxDataSeriesPoint.Parent = Nothing
        Set mxDataSeriesPoint.ParentMap = Nothing
    Next
    Set ciDataSeriesPoints = New Collection
    
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataSeriesPoints.Clear", Err.Description, Erl

End Sub


'----------------------------------------------------------
'-- Purpose       : True when a point with that key is registered (tolerant lookup)
'-- Prerequisites : none
'-- Invoked       : mxDataChart>SetSeriesFillVisible, >SetSeriesLineVisible ;
'                   mxDataShapesFormatter>SetDChartSeriesFillColor, >SetDChartSeriesLineColor
'-- Args          : sKey = the point key
'-- Returns       : Boolean
'----------------------------------------------------------
Public Function Exists(ByVal sKey As String) As Boolean

    On Error GoTo ErrH:

Dim v As Object

    On Error Resume Next
    Set v = Me.Item(sKey)
    On Error GoTo ErrH:
    If Not v Is Nothing Then Exists = True

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataSeriesPoints.Exists", Err.Description, Erl

End Function


'----------------------------------------------------------
' Events (Class)
'----------------------------------------------------------
Private Sub Class_Initialize()
   #If mxDEBUG Then
   plDataSeriesPointsCollInstances = plDataSeriesPointsCollInstances + 1
   #End If
   Set ciDataSeriesPoints = New Collection
End Sub

Private Sub Class_Terminate()
    #If mxDEBUG Then
    plDataSeriesPointsCollInstances = plDataSeriesPointsCollInstances - 1
    #End If
End Sub
