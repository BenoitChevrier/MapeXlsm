VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "mxDataSeries"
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
' Class name    : mxDataSeries
' Hierarchy     : ThisWorkbook > mxMaps > mxMap > mxDataShapes > mxDataShape > mxDataChart > mxDataSeriesCollection > mxDataSeries
' Purpose       : Wrapper for one Chart Series and its points
' Depends on    : mxDataSeriesCollection, mxMap, mxMapIDsHandler, mxDataSeriesPoints
'
'------------------------------------------------------------------------------


'--------------------------------------
' Properties
'--------------------------------------
' Parent                                mxDataSeriesCollection              Read-Write  : parent collection
' ParentMap                             mxMap                               Read-Write  : also wires MapIDsHandler
' MapIDsHandler                         mxMapIDsHandler                     Read-Only   : set through ParentMap
' ParentChart                           Chart                               Read-Write  : the parent Excel Chart
' ParentSeriesCollection                SeriesCollection                    Read-Write  : write-once ; the chart's series collection
' BuiltInObject                         Series                              Read-Write  : the underlying Excel Series
' MxPoints                              mxDataSeriesPoints                  Read-Write  : the series points
' InstanceUID                           String                              Read-Write  : unique ID
' DataLabels                            DataLabels                          Read-Only   : the series data labels (Excel)
' SeriesCollectionIndex                 Integer                             Read-Write  : index in the chart series collection
' HasDataLabels                         Boolean                             Read-Write  : wraps Series.HasDataLabels
' HasLeaderLines                        Boolean                             Read-Write  : wraps Series.HasLeaderLines
'--------------------------------------

'--------------------------------------
' Methods
'--------------------------------------
' Public ReleaseSeries                  ()                                              : releases series
'--------------------------------------


Option Explicit

' Class properties variables
Private cpParent                        As mxDataSeriesCollection
Private cpParentMap                     As mxMap
Private cpMapIDsHandler                 As mxMapIDsHandler
Private cpParentChart                   As Chart
Private cpParentSeriesCollection        As SeriesCollection
Private cpBuiltInObject                 As Series
Private cpPoints                        As mxDataSeriesPoints
Private cpInstanceUID                   As String
Private cpSeriesCollectionIndex         As Long
Private cpHasDataLabels                 As Boolean
Private cpHasLeaderLines                As Boolean


'----------------------------------------------------------
' Properties
'----------------------------------------------------------

''''''''''''''
' Parent
''''''''''''''
Public Property Set Parent(mxParent As mxDataSeriesCollection)
    Set cpParent = mxParent
End Property

Public Property Get Parent() As mxDataSeriesCollection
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
' ParentChart
''''''''''''''
Public Property Set ParentChart(ByVal NewParentChart As Chart)
    Set cpParentChart = NewParentChart
End Property

Public Property Get ParentChart() As Chart
    Set ParentChart = cpParentChart
End Property

''''''''''''''
' ParentSeriesCollection
''''''''''''''
Public Property Set ParentSeriesCollection(oParentSeriesCollection As SeriesCollection)
    If (cpParentSeriesCollection Is Nothing) Or (oParentSeriesCollection Is Nothing) Then Set cpParentSeriesCollection = oParentSeriesCollection
End Property

Public Property Get ParentSeriesCollection() As SeriesCollection
    Set ParentSeriesCollection = cpParentSeriesCollection
End Property

''''''''''''''
' BuiltInObject
''''''''''''''
Public Property Set BuiltInObject(ByVal oXlSeries As Series)
    Set cpBuiltInObject = oXlSeries
End Property

Public Property Get BuiltInObject() As Series
    Set BuiltInObject = cpBuiltInObject
End Property

''''''''''''''
' MxPoints
''''''''''''''
Public Property Set MxPoints(ByVal MxPoints As mxDataSeriesPoints)
    Set cpPoints = MxPoints
End Property

Public Property Get MxPoints() As mxDataSeriesPoints
    Set MxPoints = cpPoints
End Property

''''''''''''''
' InstanceUID
''''''''''''''
Public Property Let InstanceUID(ByVal sInstanceUID As String)
    cpInstanceUID = sInstanceUID
End Property

Public Property Get InstanceUID() As String
    InstanceUID = cpInstanceUID
End Property

''''''''''''''
' DataLabels
''''''''''''''
Public Property Get DataLabels() As DataLabels
    Set DataLabels = Me.BuiltInObject.DataLabels
End Property

''''''''''''''
' SeriesCollectionIndex
''''''''''''''
Public Property Let SeriesCollectionIndex(ByVal iSeriesCollectionIndex As Long)
    cpSeriesCollectionIndex = iSeriesCollectionIndex
End Property

Public Property Get SeriesCollectionIndex() As Long
    SeriesCollectionIndex = cpSeriesCollectionIndex
End Property

''''''''''''''
' HasDataLabels
''''''''''''''
Public Property Let HasDataLabels(ByVal bHasDataLabels As Boolean)
    cpHasDataLabels = bHasDataLabels
    '-- written only when it changes : the loading of a map reads the chart, it must not write on it
    If Me.BuiltInObject.HasDataLabels <> bHasDataLabels Then Me.BuiltInObject.HasDataLabels = bHasDataLabels
End Property

Public Property Get HasDataLabels() As Boolean
    HasDataLabels = cpHasDataLabels
End Property

''''''''''''''
' HasLeaderLines
''''''''''''''
Public Property Let HasLeaderLines(ByVal bHasLeaderLines As Boolean)
    cpHasLeaderLines = bHasLeaderLines
    If Me.BuiltInObject.HasLeaderLines <> bHasLeaderLines Then Me.BuiltInObject.HasLeaderLines = bHasLeaderLines
End Property

Public Property Get HasLeaderLines() As Boolean
    HasLeaderLines = cpHasLeaderLines
End Property


'----------------------------------------------------------
' Methods
'----------------------------------------------------------

'----------------------------------------------------------
'-- Purpose       : Severs every link the series holds, its points sub-graph included, so
'                   that it dies with its collection. The series holds ParentMap and is
'                   wired back to its collection : left in place, it pins the whole map
'-- Prerequisites : none
'-- Invoked       : mxDataSeriesCollection>Clear, >RemoveMxDataSeries
'-- Args          : none
'----------------------------------------------------------
Public Sub ReleaseSeries()

    If Not cpPoints Is Nothing Then
        cpPoints.Clear
        Set cpPoints.Parent = Nothing
        Set cpPoints.ParentMap = Nothing
    End If
    Set cpPoints = Nothing

    Set cpBuiltInObject = Nothing
    Set cpParentSeriesCollection = Nothing
    Set cpParentChart = Nothing

    Set cpMapIDsHandler = Nothing
    Set cpParentMap = Nothing
    Set cpParent = Nothing

End Sub


'----------------------------------------------------------
' Events (Class)
'----------------------------------------------------------
Private Sub Class_Initialize()
    #If mxDEBUG Then
    plDataSeriesInstances = plDataSeriesInstances + 1
    #End If
End Sub

Private Sub Class_Terminate()
    #If mxDEBUG Then
    plDataSeriesInstances = plDataSeriesInstances - 1
    #End If
End Sub
