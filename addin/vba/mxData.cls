VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "mxData"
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
' Class name    : mxData
' Hierarchy     : ThisWorkbook > mxMaps > mxMap > mxData
' Purpose       : The map's data table. Implements gpcTable (all its members are re-exposed
'                 by delegation) and adds sum / average calculation features
' Depends on    : gpcTable, gpcSortableList, mxMap, mxMapIDsHandler, mxSectorShape,
'                 mxDataShapeType, mxDataShapeTypeToken
'
'------------------------------------------------------------------------------


'--------------------------------------
' Properties (inherited)
'--------------------------------------
' See gpcTable
'--------------------------------------

'--------------------------------------
' Properties (own)
'--------------------------------------
' ParentMap                             mxMap                               Read-Write  : also wires MapIDsHandler
' MapIDsHandler                         mxMapIDsHandler                     Read-Only   : set through ParentMap
'--------------------------------------

'--------------------------------------
' Methods (own)
'--------------------------------------
' Public  InitDataTable                 ()                                              : builds the data table from the source sheet
' Public  SaveToSheet                   ()                                              : writes the data table to the backup sheet
' Public  Load                          ()                                              : loads the data table from the backup sheet
' Public  Update                        ()                                              : rebuilds the data table and saves it
' Public  MaxValueInList                (ByVal vListID As Variant) As Double            : greatest numeric value in a list
' Public  MinValueInList                (ByVal vListID As Variant) As Double            : smallest numeric value in a list
' Public  GroupNumericValues            (ByVal sTokenID As String, _
'                                       ByVal cMembers As Collection, _
'                                       ByVal sLevel As String, _
'                                       ByVal sWeightTokenID As String, _
'                                       ByRef avValues() As Variant, _
'                                       ByRef avWeights() As Variant) As Long          : the numeric values a group aggregates, and their weights
'--------------------------------------

Option Explicit

Implements gpcTable

Option Base 1

'-- Class variable
Private ciTable As gpcTable

'-- Class properties variables
Private cpParentMap         As mxMap
Private cpMapIDsHandler     As mxMapIDsHandler


'----------------------------------------------------------
' Properties (inherited)
'----------------------------------------------------------

''''''''''''''
' Count
''''''''''''''
Private Property Get gpcTable_Count() As Long
    gpcTable_Count = ciTable.Count
End Property

Public Property Get Count() As Long
    Count = gpcTable_Count
End Property

''''''''''''''
' Item
''''''''''''''
Private Property Get gpcTable_Item(ByVal vListIndexOrID As Variant, ByVal vKey As Variant) As Variant
    gpcTable_Item = ciTable.Item(vListIndexOrID, vKey)
End Property

Public Property Get Item(ByVal vListIndexOrID As Variant, ByVal vKey As Variant) As Variant
Attribute Item.VB_UserMemId = 0
    Item = gpcTable_Item(vListIndexOrID, vKey)
End Property

Private Property Set gpcTable_Item(ByVal vListIndexOrID As Variant, ByVal vKey As Variant, ByVal vValue As Variant)
    Set ciTable.Item(vListIndexOrID, vKey) = vValue
End Property

Public Property Set Item(ByVal vListIndexOrID As Variant, ByVal vKey As Variant, ByVal vValue As Variant)
    Set gpcTable_Item(vListIndexOrID, vKey) = vValue
End Property

Private Property Let gpcTable_Item(ByVal vListIndexOrID As Variant, ByVal vKey As Variant, ByVal vValue As Variant)
    ciTable.Item(vListIndexOrID, vKey) = vValue
End Property

Public Property Let Item(ByVal vListIndexOrID As Variant, ByVal vKey As Variant, ByVal vValue As Variant)
    gpcTable_Item(vListIndexOrID, vKey) = vValue
End Property

''''''''''''''
' ListsKeys
''''''''''''''
Private Property Let gpcTable_ListsKeys(ByVal index As Long, ByVal vValue)
     ListsKeys(index) = vValue
End Property

Public Property Let ListsKeys(ByVal index As Long, ByVal vValue)
    gpcTable_ListsKeys(index) = vValue
End Property

Private Property Get gpcTable_ListsKeys(Optional ByVal index As Long)
    gpcTable_ListsKeys = ciTable.ListsKeys(index)
End Property

Public Property Get ListsKeys(Optional ByVal index As Long)
    ListsKeys = gpcTable_ListsKeys(index)
End Property

''''''''''''''
' Parent
''''''''''''''
Private Property Set gpcTable_Parent(ByVal oParent As Object)
    Set ciTable.Parent = oParent
End Property

Private Property Get gpcTable_Parent() As Object
    Set gpcTable_Parent = ciTable.Parent
End Property

Public Property Set Parent(ByVal oParent As Object)
    Set gpcTable_Parent = oParent
End Property

Public Property Get Parent() As Object
    Set Parent = gpcTable_Parent
End Property

''''''''''''''
' Lists
''''''''''''''
Private Property Get gpcTable_Lists()
    gpcTable_Lists = ciTable.Lists
End Property

Public Property Get Lists()
    Lists = gpcTable_Lists
End Property

''''''''''''''
' RowsHeaders
''''''''''''''
Private Property Get gpcTable_RowsHeaders() As gpcDictionary
    Set gpcTable_RowsHeaders = ciTable.RowsHeaders
End Property

Public Property Get RowsHeaders() As gpcDictionary
    Set RowsHeaders = gpcTable_RowsHeaders
End Property

''''''''''''''
' HeightOnSheet
''''''''''''''
Private Property Get gpcTable_HeightOnSheet() As Long
    gpcTable_HeightOnSheet = ciTable.HeightOnSheet
End Property

Public Property Get HeightOnSheet() As Long
    HeightOnSheet = gpcTable_HeightOnSheet
End Property

''''''''''''''
' WidthOnSheet
''''''''''''''
Private Property Get gpcTable_WidthOnSheet() As Long
    gpcTable_WidthOnSheet = ciTable.WidthOnSheet
End Property

Public Property Get WidthOnSheet() As Long
    WidthOnSheet = gpcTable_WidthOnSheet
End Property


'----------------------------------------------------------
' Properties (own)
'----------------------------------------------------------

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
' Methods (inherited)
'----------------------------------------------------------

''''''''''''''
' GetList
''''''''''''''
Private Function gpcTable_GetList(ByVal vListIndexOrID As Variant) As gpcSortableList
    Set gpcTable_GetList = ciTable.GetList(vListIndexOrID)
End Function

Public Function GetList(ByVal vListIndexOrID As Variant) As gpcSortableList
    Set GetList = gpcTable_GetList(vListIndexOrID)
End Function

''''''''''''''
' RenameList
''''''''''''''
Private Sub gpcTable_RenameList(ByVal sOldListID As String, ByVal sNewListID As String)
    ciTable.RenameList sOldListID, sNewListID
End Sub

Public Sub RenameList(ByVal sOldListID As String, ByVal sNewListID As String)
    gpcTable_RenameList sOldListID, sNewListID
End Sub

''''''''''''''
' RemoveList
''''''''''''''
Private Sub gpcTable_RemoveList(ByVal vListKey As Variant)
    ciTable.RemoveList vListKey
End Sub

Public Sub RemoveList(ByVal vListKey As Variant)
    gpcTable_RemoveList vListKey
End Sub

''''''''''''''
' RemoveRow
''''''''''''''
Private Sub gpcTable_RemoveRow(ByVal vRowKey As Variant)
    ciTable.RemoveRow vRowKey
End Sub

Public Sub RemoveRow(ByVal vRowKey As Variant)
    gpcTable_RemoveRow vRowKey
End Sub

''''''''''''''
' RemoveRows
''''''''''''''
Private Sub gpcTable_RemoveRows(ByVal dctKeys As Object)
    ciTable.RemoveRows dctKeys
End Sub

Public Sub RemoveRows(ByVal dctKeys As Object)
    gpcTable_RemoveRows dctKeys
End Sub

''''''''''''''
' RenameRows
''''''''''''''
Private Sub gpcTable_RenameRows(ByVal dctOldToNew As Object)
    ciTable.RenameRows dctOldToNew
End Sub

Public Sub RenameRows(ByVal dctOldToNew As Object)
    gpcTable_RenameRows dctOldToNew
End Sub

''''''''''''''
' ClearOnSheet
''''''''''''''
Private Sub gpcTable_ClearOnSheet(ByRef rTopLeftCell As Range)
    ciTable.ClearOnSheet rTopLeftCell
End Sub

Public Sub ClearOnSheet(ByRef rTopLeftCell As Range)
    gpcTable_ClearOnSheet rTopLeftCell
End Sub

''''''''''''''
' FromSheet
''''''''''''''
Private Sub gpcTable_FromSheet(ByRef rTopLeftCell As Range, _
    Optional ByVal bHeadersFromSheet As Boolean = False, _
    Optional ByVal bKeysFromSheet As Boolean = False, _
    Optional ByVal iColumnsCount As Long)
    
    ciTable.FromSheet rTopLeftCell, bHeadersFromSheet, bKeysFromSheet, iColumnsCount

End Sub

Public Sub FromSheet(ByRef rTopLeftCell As Range, _
    Optional ByVal bHeadersFromSheet As Boolean = False, _
    Optional ByVal bKeysFromSheet As Boolean = False, _
    Optional ByVal iColumnsCount As Long)
    
    gpcTable_FromSheet rTopLeftCell, bHeadersFromSheet, bKeysFromSheet, iColumnsCount

End Sub

''''''''''''''
' FromArrays
''''''''''''''
Private Sub gpcTable_FromArrays(ByRef avRowKeys As Variant, ByRef avColumnKeys As Variant, ByRef avValues As Variant)
    ciTable.FromArrays avRowKeys, avColumnKeys, avValues
End Sub

Public Sub FromArrays(ByRef avRowKeys As Variant, ByRef avColumnKeys As Variant, ByRef avValues As Variant)
    gpcTable_FromArrays avRowKeys, avColumnKeys, avValues
End Sub

''''''''''''''
' AddExistingList
''''''''''''''
Private Sub gpcTable_AddExistingList(ByRef gpcSList As gpcSortableList)
    ciTable.AddExistingList gpcSList
End Sub

Public Sub AddExistingList(ByRef gpcSList As gpcSortableList)
    gpcTable_AddExistingList gpcSList
End Sub

''''''''''''''
' AddNewList
''''''''''''''
Private Sub gpcTable_AddNewList(ByVal sListID As String)
    ciTable.AddNewList sListID
End Sub

Public Sub AddNewList(ByVal sListID As String)
    gpcTable_AddNewList sListID
End Sub

''''''''''''''
' ContainsList
''''''''''''''
Private Function gpcTable_ContainsList(ByVal vListIndexOrID As Variant) As Boolean
    gpcTable_ContainsList = ciTable.ContainsList(vListIndexOrID)
End Function

Public Function ContainsList(ByVal vListIndexOrID As Variant) As Boolean
    ContainsList = gpcTable_ContainsList(vListIndexOrID)
End Function

''''''''''''''
' HasKey
''''''''''''''
Private Function gpcTable_HasKey(ByRef cHeaders As Object, ByVal sKey As String) As Boolean
    gpcTable_HasKey = ciTable.HasKey(cHeaders, sKey)
End Function

Public Function HasKey(ByRef cHeaders As Object, ByVal sKey As String) As Boolean
    HasKey = gpcTable_HasKey(cHeaders, sKey)
End Function

''''''''''''''
' AddToList
''''''''''''''
Private Sub gpcTable_AddToList( _
    ByVal vListIndexOrID As Variant, _
    ByVal vKey As Variant, _
    ByVal vItem As Variant)

    ciTable.AddToList vListIndexOrID, vKey, vItem

End Sub

Public Sub AddToList( _
    ByVal vListIndexOrID As Variant, _
    ByVal vKey As Variant, _
    ByVal vItem As Variant)

    gpcTable_AddToList vListIndexOrID, vKey, vItem

End Sub

''''''''''''''
' RemoveFromList
''''''''''''''
Private Sub gpcTable_RemoveFromList( _
    ByVal vListIndexOrID As Variant, _
    ByVal vKey As Variant)

    ciTable.RemoveFromList vListIndexOrID, vKey

End Sub

Public Sub RemoveFromList( _
    ByVal vListIndexOrID As Variant, _
    ByVal vKey As Variant)

    gpcTable_RemoveFromList vListIndexOrID, vKey

End Sub

''''''''''''''
' GetRowValues
''''''''''''''
Private Function gpcTable_GetRowValues(ByVal vRowKey As Variant) As Variant
    gpcTable_GetRowValues = ciTable.GetRowValues(vRowKey)
End Function

Public Function GetRowValues(ByVal vRowKey As Variant) As Variant
    GetRowValues = gpcTable_GetRowValues(vRowKey)
End Function

''''''''''''''
' ToArray
''''''''''''''
Private Function gpcTable_ToArray( _
    Optional ByVal bShowHeaders As Boolean = False, _
    Optional ByVal bShowKeys As Boolean = False, _
    Optional ByVal sListID As String) As Variant()
    
    gpcTable_ToArray = ciTable.ToArray(bShowHeaders, bShowKeys, sListID)
    
End Function

Public Function ToArray( _
    Optional ByVal bShowHeaders As Boolean = False, _
    Optional ByVal bShowKeys As Boolean = False, _
    Optional ByVal sListID As String) As Variant()
    
    ToArray = gpcTable_ToArray(bShowHeaders, bShowKeys, sListID)
    
End Function

''''''''''''''
' ToSheet
''''''''''''''
Private Sub gpcTable_ToSheet(rTopLeftCell As Range, _
    Optional ByVal bShowHeaders As Boolean = False, _
    Optional ByVal bShowKeys As Boolean = False, _
    Optional ByVal sListID As String)
    
    ciTable.ToSheet rTopLeftCell, bShowHeaders, bShowKeys, sListID

End Sub

Public Sub ToSheet(rTopLeftCell As Range, _
    Optional ByVal bShowHeaders As Boolean = False, _
    Optional ByVal bShowKeys As Boolean = False, _
    Optional ByVal sListID As String)
    
    gpcTable_ToSheet rTopLeftCell, bShowHeaders, bShowKeys, sListID

End Sub

''''''''''''''
' Clear
''''''''''''''
Private Sub gpcTable_Clear()
    ciTable.Clear
End Sub

Public Sub Clear()
    gpcTable_Clear
End Sub

''''''''''''''
' ClearRows
''''''''''''''
Private Sub gpcTable_ClearRows()
    ciTable.ClearRows
End Sub

Public Sub ClearRows()
    gpcTable_ClearRows
End Sub

''''''''''''''
' Clone
''''''''''''''
Private Function gpcTable_Clone() As gpcTable
    Set gpcTable_Clone = ciTable.Clone
End Function

Public Function Clone() As gpcTable
    Set Clone = gpcTable_Clone
End Function

''''''''''''''
' Sort
''''''''''''''
Private Sub gpcTable_Sort(Optional ByVal emxSortingColumn As peFCT_SLISTS_SORTING = peFCT_SLISTS_SORTING_BYKEYS)
    ciTable.Sort emxSortingColumn
End Sub

Public Sub Sort(Optional ByVal emxSortingColumn As peFCT_SLISTS_SORTING = peFCT_SLISTS_SORTING_BYKEYS)
    gpcTable_Sort emxSortingColumn
End Sub

''''''''''''''
' AllListsSortedBySameMode
''''''''''''''
Private Function gpcTable_AllListsSortedBySameMode() As Boolean
    gpcTable_AllListsSortedBySameMode = ciTable.AllListsSortedBySameMode
End Function

Public Function AllListsSortedBySameMode() As Boolean
    AllListsSortedBySameMode = gpcTable_AllListsSortedBySameMode
End Function


'----------------------------------------------------------
' Methods (own)
'----------------------------------------------------------

'----------------------------------------------------------
'-- Purpose       : initializes data table
'-- Prerequisites : mxMap>DataSheetName must point to a valid map data source
'-- Invoked       : Me>Update ; mxMap>InitDShpTypesDataDShapes
'----------------------------------------------------------
Public Sub InitDataTable()

    On Error GoTo ErrH:

Dim dctSectorSourceID       As Object
Dim mxSctShp                As mxSectorShape
Dim mxDShpType              As mxDataShapeType
Dim mxDShpTypeToken         As mxDataShapeTypeToken
Dim avDataSourceRange()
Dim vSearchedValue          As Variant
Dim sKey                    As String
Dim i                       As Long
Const iDATAKEYCOLUMN        As Integer = 2 'N.B: constant. See ciARRAYXY_DATASHEET_COL_INIT in mxMapDataSheet
            
    '-- Data Source
    With Me.Parent.DataSheet
        avDataSourceRange = Me.Parent.MapDataSheet.GetDataArray
            
    '-- Optimizes search with a dictionary of sectors ID
        Set dctSectorSourceID = New gpcDictionary
        For i = 1 To UBound(avDataSourceRange)
            sKey = CStr(avDataSourceRange(i, iDATAKEYCOLUMN))
            dctSectorSourceID(sKey) = i
        Next i
    End With
    
    For Each mxDShpType In Me.Parent.DataShapeTypes
        For Each mxDShpTypeToken In mxDShpType.Tokens
            If mxDShpTypeToken.IsUsedForCalculations = True Then 'excludes all DataTypeTokens not corresponding to a data
                Me.AddNewList mxDShpTypeToken.TokenID
                For Each mxSctShp In Me.Parent.SectorShapes
                    If mxSctShp.IsMain Then
                        sKey = mxSctShp.SectorSourceID
                        'In case sector ID does not exist in data source
                        If Not dctSectorSourceID.Exists(sKey) Then
                            Me(mxDShpTypeToken.TokenID, sKey) = ThisWorkbook.Maps.MapsLocalizer.GetText("WKS_DTASHEET_CLL_VLUE_NOTDEFINED")
                        Else
                            vSearchedValue = avDataSourceRange(dctSectorSourceID(sKey), mxDShpTypeToken.DataColumnIndexInSource)
                            ' a drawable value becomes a Double ; an empty cell, a text or an error gets the
                            ' sentinel - IsNumeric alone reads an empty cell as 0 (see mxMapDataSheet>IsDataValue)
                            If Me.Parent.MapDataSheet.IsDataValue(vSearchedValue) Then
                                vSearchedValue = CDbl(vSearchedValue)
                            Else
                                vSearchedValue = ThisWorkbook.Maps.MapsLocalizer.GetText("WKS_DTASHEET_CLL_VLUE_NOTDEFINED")
                            End If
                            Me(mxDShpTypeToken.TokenID, sKey) = vSearchedValue
                        End If
                    End If
                Next
            End If
        Next
    Next
    
    '---- Calculates default groups values
    With Me.Parent
    If .AreGroupsDefined Then
        .SectorsGroups.SyncCalcSettings
        .SectorsGroups.CalculateAllValues
    End If
    End With
    
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxData.InitDataTable", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Writes data table on sheet
'-- Prerequisites : Parent.MapBackupSheet
'-- Invoked       : Me>Update ; mxDataShapes>ModifyDataShapesChartType ;
'                   mxMap>InitDShpTypesDataDShapes
'----------------------------------------------------------
Public Sub SaveToSheet()

    On Error GoTo ErrH:
        
    Me.Parent.MapBackupSheet.SaveTableData

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxData.SaveToSheet", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Loads data from bacup sheet
'-- Prerequisites : Parent.MapBackupSheet
'-- Invoked       : mxMaps>LoadMap
'----------------------------------------------------------
Public Sub Load()
    
    On Error GoTo ErrH:
    
    Me.Parent.MapBackupSheet.LoadTableData ciTable
        
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxData.Load", Err.Description, Erl
    
End Sub

'----------------------------------------------------------
'-- Purpose       : Updates data table and saves it on sheet
'-- Invoked       : mxMap>UpdateDataAndDShapes, >UpdateDTypesAndDShapes
'----------------------------------------------------------
Public Sub Update()

    On Error GoTo ErrH:
    
    Me.Clear
    Me.InitDataTable
    Me.SaveToSheet
    
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxData.Update", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Calculates maximum value in a list
'-- Prerequisites : non void list in Me
'-- Invoked       : mxDataShapeType>CalcMaxValueForType ; mxLegendShapes>ComputeGraduatedInputs
'-- Args          : list ID
'-- Returns       : max value as double
'----------------------------------------------------------
Public Function MaxValueInList(ByVal vListID As Variant) As Double

    On Error GoTo ErrH:

Dim oSList      As Object
Dim vValue      As Variant
Dim dblMaxValue As Double
Dim i           As Long

    Set oSList = Me.GetList(vListID)
    
    For i = 1 To oSList.Count
    vValue = oSList.GetByIndex(i)
        If IsNumeric(vValue) Then If CDbl(vValue) > dblMaxValue Then dblMaxValue = CDbl(vValue)
    Next

    MaxValueInList = dblMaxValue
   
    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxData.MaxValueInList", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Calculates minimum value in a list
'-- Prerequisites : non void list in Me
'-- Invoked       : mxDataShapeType>CalcMinValueForType
'-- Args          : list ID
'-- Returns       : min value as double
'----------------------------------------------------------
Public Function MinValueInList(ByVal vListID As Variant) As Double

    On Error GoTo ErrH:

Dim oSList      As Object
Dim vValue      As Variant
Dim dblMinValue As Double
Dim i           As Long

    Set oSList = Me.GetList(vListID)
    
    For i = 1 To oSList.Count
    vValue = oSList.GetByIndex(i)
        If IsNumeric(vValue) Then If CDbl(vValue) < dblMinValue Then dblMinValue = CDbl(vValue)
    Next

    MinValueInList = dblMinValue
   
    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxData.MinValueInList", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : The numeric values a group aggregates : those of its members at one level, with their
'                   weights when a weight token is given
'-- Prerequisites : the token lists hold every sector shown (Me>InitDataTable)
'-- Invoked       : mxSectorsGroup>CalculateValue
'-- Args          : sTokenID       - the data token
'                   cMembers       - the group's sector ParentedIDs
'                   sLevel         - the level aggregated
'                   sWeightTokenID - the weight token ; "" for none
'                   avValues       - [out] 1-based, the numeric values
'                   avWeights      - [out] 1-based, their weights ; not set without weight token
'-- Returns       : how many values ; 0 = nothing to aggregate
'-- N.B           : a sector counts when its value is numeric - and its weight too, when a weight token
'                   is given. Members holds ParentedIDs, the data lists are keyed by SectorSourceID
'----------------------------------------------------------
Public Function GroupNumericValues( _
    ByVal sTokenID As String, _
    ByVal cMembers As Collection, _
    ByVal sLevel As String, _
    ByVal sWeightTokenID As String, _
    ByRef avValues() As Variant, _
    ByRef avWeights() As Variant) As Long

    On Error GoTo ErrH:

Dim vMember     As Variant
Dim vValue      As Variant
Dim vWeight     As Variant
Dim sKey        As String
Dim bWeighted   As Boolean
Dim n           As Long

    If cMembers.Count = 0 Then Exit Function
    bWeighted = (Len(sWeightTokenID) > 0)
    ReDim avValues(1 To cMembers.Count)
    If bWeighted Then ReDim avWeights(1 To cMembers.Count)

    For Each vMember In cMembers
        If Me.Parent.Sectors(CStr(vMember)).Level = sLevel Then
            sKey = Me.MapIDsHandler.GetIDSourceIDFromParentedID(CStr(vMember))
            vValue = Me.Item(sTokenID, sKey)
            If IsNumeric(vValue) Then
                If bWeighted Then
                    vWeight = Me.Item(sWeightTokenID, sKey)
                    If IsNumeric(vWeight) Then
                        n = n + 1
                        avValues(n) = CDbl(vValue)
                        avWeights(n) = CDbl(vWeight)
                    End If
                Else
                    n = n + 1
                    avValues(n) = CDbl(vValue)
                End If
            End If
        End If
    Next vMember

    If n > 0 Then
        ReDim Preserve avValues(1 To n)
        If bWeighted Then ReDim Preserve avWeights(1 To n)
    End If
    GroupNumericValues = n

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxData.GroupNumericValues", Err.Description, Erl

End Function


'----------------------------------------------------------
' Events (Class)
'----------------------------------------------------------

Private Sub Class_Initialize()
   Set ciTable = New gpcTable
End Sub
