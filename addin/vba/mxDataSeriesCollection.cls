VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "mxDataSeriesCollection"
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
' Class name    : mxDataSeriesCollection
' Hierarchy     : ThisWorkbook > mxMaps > mxMap > mxDataShapes > mxDataShape > mxDataChart > mxDataSeriesCollection
' Purpose       : Collection of mxDataSeries objects (the series of a data chart)
' Depends on    : mxDataChart, mxDataSeries, mxDataSeriesPoints, mxMap, mxMapIDsHandler,
'                 mxDataShapeType, mxDataShapeTypeToken
'
'------------------------------------------------------------------------------


'--------------------------------------
' Properties
'--------------------------------------
' Count                                 Long                                Read-Only   : series count
' NewEnum                               IUnknown                            Read-Only   : enumerator for For Each (hidden member)
' Item                                  mxDataSeries                        Read-Only   : by index or InstanceUID (default member)
' Parent                                mxDataChart                         Read-Write  : parent chart
' ParentMap                             mxMap                               Read-Write  : also wires MapIDsHandler
' MapIDsHandler                         mxMapIDsHandler                     Read-Only   : set through ParentMap
'--------------------------------------

'--------------------------------------
' Methods
'--------------------------------------
' Public  AddMxDataSeries               (ByRef oParentChart As Chart, _
'                                        ByRef oXlSeries As Series, _
'                                        ByVal sMxSeriesID As String, _
'                                        ByVal iSeriesIndex as long, _
'                                        ByRef cPointNameToTokenID As Collection) As mxDataSeries _
'                                                                                       : creates and registers one data series
' Public  RenameSeriesSet               (ByVal dctOldToNew As gpcDictionary)            : renames a set of series : model UID, Excel name, collection key
' Public  RemoveMxDataSeries            (ByVal vIndexOrInstanceUID As Variant)          : removes one series from the collection
' Public  Clear                         ()                                              : empties the collection
' Public  LoadDataSeriesCollection      ()                                              : rebuilds the collection from the chart series
'--------------------------------------

Option Explicit

'----- Class instance variable
Private ciDataSeriesCollection          As Collection

'----- Class properties variables
Private cpParent                        As mxDataChart
Private cpParentMap                     As mxMap
Private cpMapIDsHandler                 As mxMapIDsHandler

'----- Class constants
Private Const csPOINTIDCHAR1            As String = "S"
Private Const csPOINTIDCHAR2            As String = "P"


'----------------------------------------------------------
' Properties
'----------------------------------------------------------

Public Property Get Count() As Long
    Count = ciDataSeriesCollection.Count
End Property

Public Property Get NewEnum() As IUnknown
Attribute NewEnum.VB_UserMemId = -4
    Set NewEnum = ciDataSeriesCollection.[_NewEnum]
End Property

Public Property Get Item(ByVal vIndexOrInstanceUID As Variant) As mxDataSeries
Attribute Item.VB_UserMemId = 0
    Set Item = ciDataSeriesCollection.Item(vIndexOrInstanceUID)
End Property

''''''''''''''
' Parent
''''''''''''''
Public Property Set Parent(ByVal oParent As mxDataChart)
    Set cpParent = oParent
End Property

Public Property Get Parent() As mxDataChart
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



'----------------------------------------------------------
' Methods
'----------------------------------------------------------

'----------------------------------------------------------
'-- Purpose       : Creates one mxDataSeries, wires it (points included) and registers it
'-- Prerequisites : oXlSeries is a valid built-in Series
'-- Invoked       : Me>LoadDataSeriesCollection ; mxDataChart>AddSeriesToModifiedChart,
'                   >AddSeriesToNewChart
'-- Args          : oParentChart = the chart ; oXlSeries = the built-in series ;
'                   sMxSeriesID = series UID ; iSeriesIndex = series index ;
'                   cPointNameToTokenID = point-name to token-ID pairs
'-- Returns       : the new mxDataSeries
'----------------------------------------------------------
Public Function AddMxDataSeries( _
    ByRef oParentChart As Chart, _
    ByRef oXlSeries As Series, _
    ByVal sMxSeriesID As String, _
    ByVal iSeriesIndex As Long, _
    ByRef cPointNameToTokenID As Collection) As mxDataSeries

    On Error GoTo ErrH:

Dim mxDSeries As mxDataSeries

    Set mxDSeries = New mxDataSeries
    
    With mxDSeries
    
    Set .Parent = Me
    Set .ParentMap = Me.ParentMap
    Set .ParentChart = oParentChart
    Set .ParentSeriesCollection = oParentChart.SeriesCollection
    Set .BuiltInObject = oXlSeries
    .InstanceUID = sMxSeriesID
    .SeriesCollectionIndex = iSeriesIndex
    .HasDataLabels = .BuiltInObject.HasDataLabels
    .HasLeaderLines = .BuiltInObject.HasLeaderLines
    Set .MxPoints = New mxDataSeriesPoints
    Set .MxPoints.Parent = mxDSeries
    Set .MxPoints.ParentMap = mxDSeries.ParentMap
    Set .MxPoints.BuiltInObject = .BuiltInObject.Points
    .MxPoints.PopulateCollection cPointNameToTokenID
        
'---- Adds DataSeries to collection, sets function and exits
    ciDataSeriesCollection.Add mxDSeries, .InstanceUID
    
    
    End With
    
    Set AddMxDataSeries = mxDSeries
    
    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataSeriesCollection.AddMxDataSeries", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Renames a set of this chart's series : model UID, Excel name and collection key -
'                   the collection is rebuilt once, in its order
'-- Prerequisites : dctOldToNew maps series UIDs (its keys) to new ones (its items) ; it may hold other
'                   charts' series, which are ignored
'-- Invoked       : mxSectorsGroups>RenameSectorLevelObjects
'-- Args          : dctOldToNew - old series UID -> new series UID
'-- N.B           : the Excel name goes with the model UID : at load the series labels are keyed by the
'                   Excel name (mxDataSeriesLabels>LoadDSeriesLabels), and a data refresh rewrites it from
'                   the model (mxDataChart>ModifySeriesFormula). Renamed on one side only, a series label
'                   would lose its attribute row
'-- N.B           : the whole collection is rebuilt in its order : removing and adding one series would
'                   send it to the end
'----------------------------------------------------------
Public Sub RenameSeriesSet(ByVal dctOldToNew As gpcDictionary)

    On Error GoTo ErrH:

Dim cRenamed    As Collection
Dim mxDSeries   As mxDataSeries
Dim sNewUID     As String

    Set cRenamed = New Collection
    For Each mxDSeries In ciDataSeriesCollection
        If dctOldToNew.Exists(mxDSeries.InstanceUID) Then
            sNewUID = dctOldToNew.Item(mxDSeries.InstanceUID)
            mxDSeries.InstanceUID = sNewUID
            mxDSeries.BuiltInObject.Name = sNewUID
        End If
        cRenamed.Add mxDSeries, mxDSeries.InstanceUID
    Next mxDSeries
    Set ciDataSeriesCollection = cRenamed

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataSeriesCollection.RenameSeriesSet", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Removes one mxDataSeries from the collection
'-- Prerequisites : valid vIndexOrInstanceUID
'-- Invoked       : mxDataChart>DeleteSeriesFromChart
'-- Args          : vIndexOrInstanceUID = series index or UID
'----------------------------------------------------------
Public Sub RemoveMxDataSeries(ByVal vIndexOrInstanceUID As Variant)
    
    On Error GoTo ErrH:
    
    ciDataSeriesCollection(vIndexOrInstanceUID).ReleaseSeries
    ciDataSeriesCollection.Remove vIndexOrInstanceUID
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataSeriesCollection.RemoveMxDataSeries", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Empties the collection
'-- Prerequisites : none
'-- Invoked       : mxDataChart>ReleaseChart ; mxDataShapes>ModifyDataShapesChartType
'-- Args          : none
'----------------------------------------------------------
Public Sub Clear()
   
    On Error GoTo ErrH:
   
Dim mxDSeries As mxDataSeries
    
    For Each mxDSeries In ciDataSeriesCollection
        mxDSeries.ReleaseSeries         'the previous line nulled the loop variable only : the series kept holding Parent and ParentMap
    Next
    Set ciDataSeriesCollection = New Collection
    
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataSeriesCollection.Clear", Err.Description, Erl
    
End Sub

'----------------------------------------------------------
'-- Purpose       : Rebuilds the collection from the chart's built-in series, mapping each
'                   point to its DataShapeTypeToken
'-- Prerequisites : Me>ParentMap>DataShapeTypes is loaded ; Me>Parent>Chart holds the series
'-- Invoked       : mxDataShapes>Load
'-- Args          : none
'----------------------------------------------------------
Public Sub LoadDataSeriesCollection()

    On Error GoTo ErrH:


Dim mxDShpType      As mxDataShapeType
Dim mxDTkn          As mxDataShapeTypeToken
Dim cPtIDToTokenID  As Collection
Dim oSrs            As Series
Dim sPtName         As String
Dim i               As Long, n As Long

    Set cPtIDToTokenID = New Collection
    n = 1
    
    With Me.Parent
    For i = 1 To .Chart.FullSeriesCollection.Count
        Set oSrs = .Chart.FullSeriesCollection(i)
        Set mxDShpType = Me.ParentMap.DataShapeTypes(Me.ParentMap.DataShapeTypes.DataShapeTypeTokenTypeIDs(Me.MapIDsHandler.GetDataShapeTypeTokenID(oSrs.Name)))
        If Me.MapIDsHandler.IsMxChartType(Me.Parent.Parent.InstanceUID, pePie) Then
        For Each mxDTkn In mxDShpType.Tokens
            If mxDTkn.IsUsedForCalculations Then
                sPtName = csPOINTIDCHAR1 & i & csPOINTIDCHAR2 & n
                cPtIDToTokenID.Add mxDTkn.TokenID, sPtName
                n = n + 1
            End If
        Next
        Else
            sPtName = csPOINTIDCHAR1 & i & csPOINTIDCHAR2 & n
            cPtIDToTokenID.Add mxDShpType.Tokens(i + 1).TokenID, sPtName
        End If
        Me.AddMxDataSeries .Chart, oSrs, oSrs.Name, i, cPtIDToTokenID
    Next
    End With

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataSeriesCollection.LoadDataSeriesCollection", Err.Description, Erl

End Sub


'----------------------------------------------------------
' Events (Class)
'----------------------------------------------------------
Private Sub Class_Initialize()
   #If mxDEBUG Then
   plDataSeriesCollInstances = plDataSeriesCollInstances + 1
   #End If
   Set ciDataSeriesCollection = New Collection
End Sub

Private Sub Class_Terminate()
    #If mxDEBUG Then
    plDataSeriesCollInstances = plDataSeriesCollInstances - 1
    #End If
End Sub
