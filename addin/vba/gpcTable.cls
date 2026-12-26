VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "gpcTable"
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
' Class name    :   gpcTable
' Hierarchy     :   None
' Purpose       :   Implements a table ( = a dictionary of gpcSortableList objects)
' Depends on    :   gpcDictionary, gpcSortableList, fmodArraysFunctions, fmodRangesFunctions
'
'------------------------------------------------------------------------------


'--------------------------------------
' Properties
'--------------------------------------
' Count                                 Long                                Read-Only   : number of lists in the table
' Item(vListIndexOrID, vKey)            Variant                             Read-Write  : value at (list, row key) ; the class default member
' Parent                                Object                              Read-Write  : the owner object
' ListsKeys(Optional index)             Variant                             Read-Only   : the list IDs (all, or the index-th)
' Lists                                 Collection                          Read-Only   : the lists (gpcSortableList) as a collection
' RowsHeaders                           gpcDictionary                       Read-Only   : the shared row keys
' HeightOnSheet                         Long                                Read-Only   : rows of the block this instance last wrote or read on a sheet (0 = none)
' WidthOnSheet                          Long                                Read-Only   : columns of that block (0 = none)
'--------------------------------------

'--------------------------------------
' Methods
'--------------------------------------
' Public  AddExistingList             (ByRef gpcSLst As gpcSortableList)                : adds an existing gpcSortableList to the table
' Public  AddNewList                  (ByVal sListID As String)                         : adds a new empty list to the table
' Public  RemoveList                  (ByVal vListID As Variant)                        : removes a list (by ID) from the table
' Public  RemoveRow                   (ByVal vKey As Variant)                           : removes a row key from every list and from RowsHeaders
' Public  RemoveRows                  (ByVal dctKeys As Object)                         : removes a set of row keys, one pass per list' Public  Clear                       ()                                                : empties the table (drops all lists and rows)
' Public  RenameRows                  (ByVal dctOldToNew As Object)                     : renames a set of row keys, one pass per list ; fail-loud, all or nothing
' Public  ClearRows                   ()                                                : empties every row but keeps the list / column structure
' Public  GetList                     (ByVal vListIndexOrID As Variant) _
'                                                                   As gpcSortableList  : returns a list by index or ID
' Public  RenameList                  (ByVal sOldListID As String, _
'                                      ByVal sNewListID As String)                      : renames a list
' Public  AddToList                   (ByVal vListIndexOrID As Variant, _
'                                      ByVal vKey As Variant, _
'                                      ByVal vItem As Variant)                          : adds a key / item to a list
' Public  RemoveFromList              (ByVal vListIndexOrID As Variant, _
'                                      ByVal vKey As Variant)                           : removes a key from one list (per-list twin of RemoveRow)
' Public  ContainsList                (ByVal vListIndexOrID As Variant) As Boolean      : True if the table contains the list
' Public  HasKey                      (ByRef cHeaders As Object, _
'                                      ByVal sKey As String) As Boolean                 : True if a headers collection has the key
' Public  GetRowValues                (ByVal vRowKey As Variant) As Variant             : every value of one row, in list order, in a single pass
' Public  ToArray                     (Optional ByVal sListID As String, _
'                                      Optional ByVal bWithColumnKeys As Boolean = False, _
'                                      Optional ByVal bWithRowKeys As Boolean = False) _
'                                                                          As Variant() : converts the table (or one list) to a 2D array
' Public  ToSheet                     (ByRef rTopLeftCell As Range, _
'                                      Optional ByVal bWithColumnKeys As Boolean = False, _
'                                      Optional ByVal bWithRowKeys As Boolean = False, _
'                                      Optional ByVal sListID As String)                : writes the table to a worksheet range
' Public  ClearOnSheet                (ByRef rTopLeftCell As Range)                     : clears the block this instance last wrote or read, then forgets it
' Public  FromSheet                   (ByRef rTopLeftCell As Range, _
'                                      Optional ByVal bWithColumnKeys As Boolean = False, _
'                                      Optional ByVal bWithRowKeys As Boolean = False, _
'                                      Optional ByVal iColumnsCount as long)         : loads the table from a worksheet range
' Public  FromArrays                  (ByRef avRowKeys As Variant, _
'                                      ByRef avColumnKeys As Variant, _
'                                      ByRef avValues As Variant)                       : loads a new or cleared table from arrays, one bulk load per list
' Public  Clone                       () As gpcTable                                    : independent deep copy (used for the formatting snapshot / undo)
' Public  Sort                        (Optional ByVal emxSORTINGMODE _
'                                       As peFCT_SLISTS_SORTING = _
'                                       peFCT_SLISTS_SORTING_BYKEYS)                    : sorts all lists together by the given mode
' Public  AllListsSortedBySameMode    () As Boolean                                     : True if every list shares the same sort mode
'
' === Helpers ===
' Private ResolveListKey              (ByVal vListIndexOrID As Variant) As String       : resolves a numeric index or ID to the list's string key
' Private AssertAligned               (ByVal sCallerName As String)                     : fail-loud check : all lists share the row-key count
'--------------------------------------

Option Explicit
Option Base 1

'----- Instance variable
Private ciTable                         As gpcDictionary

'----- Properties variables
Private cpParent                        As Object
Private cpRowKeys                       As Object
Private cpHeightOnSheet                 As Long
Private cpWidthOnSheet                  As Long


'----------------------------------------------------------
' Properties
'----------------------------------------------------------
''''''''''''''
' Count
''''''''''''''
Public Property Get Count() As Long
    Count = ciTable.Count
End Property

''''''''''''''
' Item
''''''''''''''
Public Property Get Item( _
    ByVal vListIndexOrID As Variant, _
    ByVal vKey As Variant) As Variant
Attribute Item.VB_UserMemId = 0
    
    On Error Resume Next
    Dim lErrNumber As Long
    vListIndexOrID = ResolveListKey(vListIndexOrID)
    lErrNumber = Err.Number
    On Error GoTo ErrH:
    
    If lErrNumber <> 0 Then Err.Raise -2456804, "gpcTable.Item(Get)", "No list found with index passed in argument"
    
    If Not ciTable.Exists(vListIndexOrID) Then Err.Raise -23456789, "gpcTable.Item(Get)", "List : """ & vListIndexOrID & """ does not belong to table"
    
    '-- Resolves the list and the row index once : the previous form evaluated the whole
    '   ciTable.item(list).item(key) chain twice (IsObject test, then read)
    Dim oList As gpcSortableList
    Dim lIdx  As Long
    Set oList = ciTable.Item(vListIndexOrID)
    lIdx = oList.IndexOfKey(vKey)
    If lIdx < 1 Then Err.Raise -986916309, "gpcTable.Item(Get)", _
        "Key does not exist in list " & CStr(vListIndexOrID) & " : " & CStr(vKey)
    If IsObject(oList.GetByIndex(lIdx)) Then
        Set Item = oList.GetByIndex(lIdx)
    Else
        Item = oList.GetByIndex(lIdx)
    End If

    Exit Property

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "gpcTable.Item(Get)", Err.Description, Erl

End Property

Public Property Set Item( _
    ByVal vListIndexOrID As Variant, _
    ByVal vKey As Variant, _
    ByVal vValue As Variant)
    
Dim i As Long
    
    On Error Resume Next
    Dim lErrNumber As Long
    vListIndexOrID = ResolveListKey(vListIndexOrID)
    lErrNumber = Err.Number
    On Error GoTo ErrH:
    ' List index
    If lErrNumber <> 0 Then Err.Raise -2456804, "gpcTable.Item(Set)", "No list found with index passed in argument"
    ' List ID
    If Not ciTable.Exists(vListIndexOrID) Then Err.Raise -23456789, , "List : """ & vListIndexOrID & """ does not belong to table"
    
'---- New row key for the table : seeds it in every list (Nothing) and registers it
'     (pre-surgery this registration was done by the list's Add through ParentTable)
    Dim oList As gpcSortableList
    If Not cpRowKeys.Exists(vKey) Then
        For i = 0 To Me.Count - 1
            '-- early-bound on purpose : AddInList is Friend, invisible to a late-bound call
            Set oList = ciTable.Items()(i)
            oList.AddInList vKey, Nothing
        Next
        cpRowKeys.Add vKey, vKey
    End If

'---- Sets the value for the key in the target list ; the key may be known to the
'     table but still absent from this list (added to another list via AddToList)
    Set oList = ciTable.Item(vListIndexOrID)
    If oList.IndexOfKey(vKey) >= 1 Then
        Set oList.Item(vKey) = vValue
    Else
        oList.AddInList vKey, vValue
    End If
        
Exit Property

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "gpcTable.Item(Set)", Err.Description, Erl

End Property

Public Property Let Item( _
    ByVal vListIndexOrID As Variant, _
    ByVal vKey As Variant, _
    ByVal vValue As Variant)
    
Dim i As Long

'---- Checks if list index or list ID exists in table
    On Error Resume Next
    Dim lErrNumber As Long
    vListIndexOrID = ResolveListKey(vListIndexOrID)
    lErrNumber = Err.Number
    On Error GoTo ErrH:
    ' List index
    If lErrNumber <> 0 Then Err.Raise -2456804, "gpcTable.Item(Let)", "No list found with index passed in argument"
    ' List ID
    If Not ciTable.Exists(vListIndexOrID) Then Err.Raise -23456789, , "List : """ & vListIndexOrID & """ does not belong to table"

'---- New row key for the table : seeds it in every list (Empty) and registers it
'     (pre-surgery this registration was done by the list's Add through ParentTable)
    Dim oList As gpcSortableList
    If Not cpRowKeys.Exists(vKey) Then
        For i = 0 To Me.Count - 1
            '-- Early-bound on purpose : AddInList is Friend, invisible to a late-bound call
            Set oList = ciTable.Items()(i)
            oList.AddInList vKey, Empty
        Next
        cpRowKeys.Add vKey, vKey
    End If

'---- Sets the value for the key in the target list ; the key may be known to the
'     table but still absent from this list (added to another list via AddToList)
    Set oList = ciTable.Item(vListIndexOrID)
    If oList.IndexOfKey(vKey) >= 1 Then
        oList.Item(vKey) = vValue
    Else
        oList.AddInList vKey, vValue
    End If
        
    Exit Property

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "gpcTable.Item(Let)", Err.Description, Erl

End Property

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
' ListsKeys
''''''''''''''
Public Property Get ListsKeys(Optional ByVal index As Long)
    ' index = 0 means argument "index" is missing
    If index = 0 Then ListsKeys = ciTable.Keys Else ListsKeys = ciTable.Keys()(index - 1)
End Property

''''''''''''''
' Lists
''''''''''''''
' Collection of all SortedLists of the table
Public Property Get Lists()
    On Error GoTo ErrH:
    Lists = ciTable.Items
    Exit Property
ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "gpcTable.Lists(Get)", Err.Description, Erl
End Property

''''''''''''''
' RowsHeaders
''''''''''''''
Public Property Get RowsHeaders() As gpcDictionary
    Set RowsHeaders = cpRowKeys
End Property

''''''''''''''
' HeightOnSheet
''''''''''''''
Public Property Get HeightOnSheet() As Long
    HeightOnSheet = cpHeightOnSheet
End Property

''''''''''''''
' WidthOnSheet
''''''''''''''
Public Property Get WidthOnSheet() As Long
    WidthOnSheet = cpWidthOnSheet
End Property


'----------------------------------------------------------
' Methods
'----------------------------------------------------------

'----------------------------------------------------------
'-- Purpose       : adds an exiting list to table
'-- Prerequisites : the list has a defined ListID.
'-- Invoked       : Me>Clone
'-- Args          : existing list
'----------------------------------------------------------
Public Sub AddExistingList(ByRef gpcSLst As gpcSortableList)

    On Error GoTo ErrH:

Dim sListID As String
Dim i       As Long

    sListID = gpcSLst.ListID
    If sListID = "" Then Err.Raise -23456790, , "ListID must be defined in order to add a list to the table"
    
    ciTable.Add sListID, gpcSLst

    '-- Updates RowsHeaders
    gpcSLst.BelongsToTable = True
    For i = 1 To gpcSLst.Count
        If Not cpRowKeys.Exists(gpcSLst.GetKey(i)) Then cpRowKeys.Add gpcSLst.GetKey(i), gpcSLst.GetKey(i)
    Next

    Exit Sub
      
ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "gpcTable.AddExistingList", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : adds a new list to table
'-- Prerequisites : none
'-- Invoked       : public API; Me>RenameList
'-- Args          : ID of the new list to add
'----------------------------------------------------------
Public Sub AddNewList(ByVal sListID As String)
    
    On Error GoTo ErrH:

Dim gpcSLst As gpcSortableList

    Set gpcSLst = New gpcSortableList
    ciTable.Add sListID, gpcSLst
    gpcSLst.BelongsToTable = True
    gpcSLst.ListID = sListID
    Exit Sub
      
ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "gpcTable.AddNewList", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : removes a list from a table
'-- Prerequisites : existing list
'-- Invoked       : Me>RenameList ; public API
'-- Args          : key of list to delete
'----------------------------------------------------------
Public Sub RemoveList(ByVal vListID As Variant)

    On Error GoTo ErrH:

    If Not ciTable.Exists(vListID) Then Err.Raise -23456789, , "List : """ & vListID & """ does not belong to table"
    
'---- Severs the membership before removal : the list may be externally held, and once out
'     of the table its standalone API (AutoSort, Clear) must reopen
    Me.GetList(vListID).BelongsToTable = False

'---- Removes list from ciTable collection
    ciTable.Remove vListID
    
'---- Clears RowsHeaders if there are no more lists in table
    If ciTable.Count = 0 Then cpRowKeys.RemoveAll

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "gpcTable.RemoveList", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Removes a row key from every list and from RowsHeaders
'-- Prerequisites : none
'-- Invoked       : public API
'-- Args          : row key
'----------------------------------------------------------
Public Sub RemoveRow(ByVal vKey As Variant)

    On Error GoTo ErrH:

Dim gpcSLst As gpcSortableList
Dim i As Long

    '-- GetList resolves numeric indexes ; ciTable.Item(i) would look up the
    '   numeric KEY i (lists are keyed by String IDs), returning Empty -> #424.
    For i = 1 To Me.Count
        Set gpcSLst = Me.GetList(i)
        If gpcSLst.ContainsKey(vKey) Then gpcSLst.RemoveAtInList gpcSLst.IndexOfKey(vKey)
    Next
    If cpRowKeys.Exists(vKey) Then cpRowKeys.Remove vKey

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "gpcTable.RemoveRow", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Removes a set of row keys from every list and from RowsHeaders, one compaction
'                   pass per list (gpcSortableList>RemoveKeysInList)
'-- Prerequisites : dctKeys holds the row keys to drop as its keys (values ignored)
'-- Invoked       : public API
'-- Args          : dctKeys - the row keys ; a key absent from the table is ignored
'-- N.B           : the batch twin of Me>RemoveRow, whose loop costs O(rows) per key and per list.
'                   Every list drops the same keys and keeps its order : the alignment holds
'----------------------------------------------------------
Public Sub RemoveRows(ByVal dctKeys As Object)

    On Error GoTo ErrH:

Dim vKey As Variant
Dim i    As Long

    If dctKeys.Count = 0 Then Exit Sub

    For i = 1 To Me.Count
        Me.GetList(i).RemoveKeysInList dctKeys
    Next
    For Each vKey In dctKeys.Keys
        If cpRowKeys.Exists(vKey) Then cpRowKeys.Remove vKey
    Next

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "gpcTable.RemoveRows", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Renames a set of row keys in every list and in RowsHeaders, one pass per list
'                   (gpcSortableList>RenameKeysInList) : the values stay where they are
'-- Prerequisites : dctOldToNew maps each old row key (its keys) to its new key (its items)
'-- Invoked       : public API
'-- Args          : dctOldToNew - old row key -> new row key
'-- N.B           : all or nothing : an old key that is not a row, two old keys sent to one new key, or a
'                   new key landing on a row that keeps its name raise before any list is touched. A key
'                   may take the name another renamed key leaves (a swap)
'-- N.B           : RowsHeaders keeps its order, which is the lists' order : Me>ToArray reads them side by
'                   side. The lists may not be sorted on their keys any more : Me>Sort before writing
'----------------------------------------------------------
Public Sub RenameRows(ByVal dctOldToNew As Object)

    On Error GoTo ErrH:

Dim dctNewKeys  As gpcDictionary
Dim dctRowKeys  As gpcDictionary
Dim vKey        As Variant
Dim vNewKey     As Variant
Dim i           As Long

    If dctOldToNew.Count = 0 Then Exit Sub

    AssertAligned "RenameRows"

'---- The contract, checked before anything changes
    Set dctNewKeys = New gpcDictionary
    For Each vKey In dctOldToNew.Keys
        If Not cpRowKeys.Exists(vKey) Then _
            Err.Raise vbObjectError + 1005, "gpcTable.RenameRows", "Row key '" & vKey & "' does not exist"
        vNewKey = dctOldToNew(vKey)
        If dctNewKeys.Exists(vNewKey) Then _
            Err.Raise vbObjectError + 1006, "gpcTable.RenameRows", "Two row keys renamed to '" & vNewKey & "'"
        dctNewKeys.Add vNewKey, vKey
        If cpRowKeys.Exists(vNewKey) And Not dctOldToNew.Exists(vNewKey) Then _
            Err.Raise vbObjectError + 1007, "gpcTable.RenameRows", "Row key '" & vNewKey & "' already exists"
    Next

'---- Every list, in place : positions stay, the lists stay aligned
    For i = 1 To Me.Count
        Me.GetList(i).RenameKeysInList dctOldToNew
    Next

'---- RowsHeaders, rebuilt in its own order
    Set dctRowKeys = New gpcDictionary
    For Each vKey In cpRowKeys.Keys
        If dctOldToNew.Exists(vKey) Then vNewKey = dctOldToNew(vKey) Else vNewKey = vKey
        dctRowKeys.Add vNewKey, vNewKey
    Next
    Set cpRowKeys = dctRowKeys

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "gpcTable.RenameRows", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : clears table
'-- Prerequisites : none
'-- Invoked       : public API
'-- Args          : none
'----------------------------------------------------------
Public Sub Clear()

    On Error GoTo ErrH:

    Dim i As Long
    For i = 1 To Me.Count
        Me.GetList(i).BelongsToTable = False
    Next i

    ciTable.RemoveAll
    Set cpRowKeys = New gpcDictionary

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "gpcTable.Clear", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Empties every row of the table (all lists + RowsHeaders)
'                   while keeping the column structure (lists, their IDs and the sort-mode registry)
'                   Aligned counterpart of a per-list Clear. To drop the columns too, use Clear.
'-- Prerequisites : none
'-- Invoked       : public API
'-- Args          : none
'----------------------------------------------------------
Public Sub ClearRows()

    On Error GoTo ErrH:

Dim i As Long

    For i = 1 To Me.Count
        Me.GetList(i).ClearInList ' GetList resolves the numeric index (never ciTable.Item(i))
    Next
    cpRowKeys.RemoveAll

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "gpcTable.ClearRows", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : gets a list
'-- Prerequisites : none
'-- Invoked       : Me (12 procedures) ; Public API
'-- Args          : list index or ID
'-- Returns       : list as gpcSortableList
'----------------------------------------------------------
Public Function GetList(ByVal vListIndexOrID As Variant) As gpcSortableList
    
    On Error Resume Next
    Dim lErrNumber As Long
    vListIndexOrID = ResolveListKey(vListIndexOrID)
    lErrNumber = Err.Number
    On Error GoTo ErrH:

    If lErrNumber <> 0 Then Err.Raise -2456804, "gpcTable.GetList", "No list found with index passed in argument"
    If Not ciTable.Exists(vListIndexOrID) Then Err.Raise -23456789, , "List : """ & vListIndexOrID & """ does not belong to table"
    
    Set GetList = ciTable.Item(vListIndexOrID)
    
    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "gpcTable.GetList", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : renames existing list
'-- Prerequisites : existing list
'-- Invoked       : public API
'-- Args          : old list ID as string ; new list ID as string
'----------------------------------------------------------
Public Sub RenameList(ByVal sOldListID As String, ByVal sNewListID As String)
    
    On Error GoTo ErrH:

Dim gpcSLst As gpcSortableList
Dim i       As Long

    If Not ciTable.Exists(sOldListID) Then Err.Raise -23456789, , "List : """ & sOldListID & """ does not belong to table"

'---- adds new list to the table
    Me.AddNewList sNewListID

'---- Populates new list items
    Set gpcSLst = Me.GetList(sOldListID)
    For i = 1 To gpcSLst.Count
        Me.AddToList sNewListID, gpcSLst.GetKey(i), gpcSLst.GetByIndex(i)
    Next i

'---- Deletes old list
    RemoveList sOldListID
    
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "gpcTable.RenameList", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : add key/item to existing list in table
'-- Prerequisites : existing list
'-- Invoked       : public API
'-- Args          : list index or ID; key/item to add
'----------------------------------------------------------
Public Sub AddToList( _
    ByVal vListIndexOrID As Variant, _
    ByVal vKey As Variant, _
    ByVal vItem As Variant)

    On Error Resume Next
    Dim lErrNumber As Long
    vListIndexOrID = ResolveListKey(vListIndexOrID)
    lErrNumber = Err.Number
    On Error GoTo ErrH:
    
    If lErrNumber <> 0 Then Err.Raise -2456804, "gpcTable.AddToList", "No list found with index passed in argument"

    If Not ciTable.Exists(vListIndexOrID) Then Err.Raise -23456789, , "List : """ & vListIndexOrID & """ does not belong to table"
  
    Dim sl As gpcSortableList
    Set sl = ciTable.Item(vListIndexOrID)
    sl.AddInList vKey, vItem
    
    If Not cpRowKeys.Exists(vKey) Then cpRowKeys.Add vKey, vKey
    
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "gpcTable.AddToList", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Removes a key from one list of the table
'-- Prerequisites : the list belongs to the table ; the key exists in that list
'-- Invoked       : Public API
'-- Args          : vListIndexOrID = list index or ID ; vKey = row key to remove
'----------------------------------------------------------
Public Sub RemoveFromList( _
    ByVal vListIndexOrID As Variant, _
    ByVal vKey As Variant)

    On Error Resume Next
    Dim lErrNumber As Long
    vListIndexOrID = ResolveListKey(vListIndexOrID)
    lErrNumber = Err.Number
    On Error GoTo ErrH:

    If lErrNumber <> 0 Then Err.Raise -2456804, "gpcTable.RemoveFromList", "No list found with index passed in argument"

    If Not ciTable.Exists(vListIndexOrID) Then Err.Raise -23456789, , "List : """ & vListIndexOrID & """ does not belong to table"

    '-- Early-bound on purpose : RemoveAtInList is Friend, invisible to a late-bound call
    Dim sl As gpcSortableList
    Dim i As Long
    Set sl = ciTable.Item(vListIndexOrID)
    If Not sl.ContainsKey(vKey) Then Err.Raise -986916309, "gpcTable.RemoveFromList", _
        "Key does not exist in list " & CStr(vListIndexOrID) & " : " & CStr(vKey)
    sl.RemoveAtInList sl.IndexOfKey(vKey)

    '-- Keeps cpRowKeys = the union of the lists' keys : unregisters the key only once no list holds it
    '   (GetList resolves numeric indexes, cf. RemoveRow)
    For i = 1 To Me.Count
        If Me.GetList(i).ContainsKey(vKey) Then Exit Sub
    Next
    If cpRowKeys.Exists(vKey) Then cpRowKeys.Remove vKey

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "gpcTable.RemoveFromList", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : identifies if table contains a given list
'-- Prerequisites : none
'-- Invoked       : Public API
'-- Args          : list index or ID
'-- Returns       : boolean
'----------------------------------------------------------
Public Function ContainsList(ByVal vListIndexOrID As Variant) As Boolean

    On Error Resume Next
    Dim lErrNumber As Long
    vListIndexOrID = ResolveListKey(vListIndexOrID)
    lErrNumber = Err.Number
    On Error GoTo ErrH:
    
    If lErrNumber <> 0 Then Err.Raise -2456804, "gpcTable.ContainsList", "No list found with index passed in argument"
    
    ContainsList = ciTable.Exists(vListIndexOrID)

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "gpcTable.ContainsList", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : tests if a collection of headers has a given key
'-- Prerequisites : none
'-- Invoked       : public API
'-- Args          : Me.ColumHeaders or Me.RowKeys, key to look for
'-- Returns       : true/false
'----------------------------------------------------------
Public Function HasKey(ByRef cHeaders As Object, ByVal sKey As String) As Boolean
    
    On Error GoTo ErrH:
    
Dim var As Variant
    
    On Error Resume Next
    var = cHeaders(sKey)
    HasKey = (Err.Number = 0)
    Err.Clear: On Error GoTo ErrH:
        
    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "gpcTable.HasKey", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Every value of one row, in list order, in a single pass. All lists of a
'                   table share the same row order (alignment invariant), so the row index is
'                   resolved once then read directly in each list
'-- Prerequisites : the row key exists ; scalar values only (object-valued lists unsupported)
'-- Invoked       : Public API
'-- Args          : vRowKey - the row key
'-- Returns       : a 1-based Variant array, indexed in list order (i.e. by the peTBL_* enums)
'----------------------------------------------------------
Public Function GetRowValues(ByVal vRowKey As Variant) As Variant

    On Error GoTo ErrH:

Dim avOut()  As Variant
Dim vLists   As Variant
Dim gpcSLst  As gpcSortableList
Dim lIdx     As Long
Dim i        As Long

    If Me.Count = 0 Then Exit Function

    vLists = ciTable.Items()                    'insertion order = list order = enum order
    ReDim avOut(1 To Me.Count)

    For i = 0 To UBound(vLists)
        Set gpcSLst = vLists(i)
        If i = 0 Then
            lIdx = gpcSLst.IndexOfKey(vRowKey)
            If lIdx < 1 Then Err.Raise -986916309, "gpcTable.GetRowValues", _
                "Key does not exist : " & CStr(vRowKey)
        End If
        avOut(i + 1) = gpcSLst.GetByIndex(lIdx)
    Next i

    GetRowValues = avOut

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "gpcTable.GetRowValues", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : converts the whole table or a list in it to array
'-- Prerequisites : none
'-- Invoked       : Me>ToSheet
'-- Args          : optional ListID, optional WithColumnKeys, optional WithRowKeys
'-- Returns       : array
'----------------------------------------------------------
Public Function ToArray( _
    Optional ByVal bWithColumnKeys As Boolean = False, _
    Optional ByVal bWithRowKeys As Boolean = False, _
    Optional ByVal sListID As String) As Variant()

    On Error GoTo ErrH:

Dim avRowKeys() As Variant, avValues() As Variant, avTmp() As Variant
Dim vListKey    As Variant, v As Variant
Dim lColOffset  As Long, lRowOffset As Long, lRowCount   As Long
Dim i           As Long, j As Long


    If Me.Count = 0 Then Err.Raise vbObjectError + 1001, "gpcTable.ToArray", "Table is empty."
    
    If Not AllListsSortedBySameMode Then Err.Raise vbObjectError + 1003, "gpcTable.ToArray", "All lists must be sorted by the same mode."

    AssertAligned "ToArray"

'---- Initializes variables
    lColOffset = IIf(bWithRowKeys, 1, 0)
    lRowOffset = IIf(bWithColumnKeys, 1, 0)
    lRowCount = cpRowKeys.Count
    If lRowCount = 0 Then Err.Raise vbObjectError + 1002, "gpcTable.ToArray", "Table has no rows."
    ReDim avTmp(1 To Me.Count + lColOffset, 1 To lRowCount + lRowOffset)
    avRowKeys = cpRowKeys.Items

'---- Converts only List/column if sListID is not missing
    If sListID <> vbNullString Then

        If Not ciTable.Exists(sListID) Then Err.Raise vbObjectError + 1000, "gpcTable.ToArray", "List: '" & sListID & "' does not exist"

        '-- Single-column output : dim 1 holds (row keys +) one list, not Me.Count
        ReDim avTmp(1 To 1 + lColOffset, 1 To lRowCount + lRowOffset)

        avValues = Me.GetList(sListID).ExportValues
        
        '- Column headers
        If bWithColumnKeys Then avTmp(1 + lColOffset, 1) = sListID
    
        '- Rows : keys in column 1, values in the single data column
        For i = 1 To lRowCount
            If bWithRowKeys Then
                avTmp(1, i + lRowOffset) = avRowKeys(i - 1)   ' cpRowKeys.Items is 1D 0-based (same as the whole-table branch)
            End If
            v = avValues(i, 1)
            If IsNull(v) Then v = "Null"
            If IsEmpty(v) Then v = "Empty"
            avTmp(1 + lColOffset, i + lRowOffset) = v
        Next
        
'---- else converts whole table
    Else
        
        i = 1
        For Each vListKey In Me.ListsKeys
            avValues = Me.GetList(vListKey).ExportValues
            If bWithColumnKeys Then avTmp(i + lColOffset, 1) = vListKey
            For j = 1 To lRowCount
                If i = 1 Then
                    If bWithRowKeys Then
                        avTmp(1, j + lRowOffset) = avRowKeys(j - 1)
                    End If
                End If
                v = avValues(j, 1)
                If IsNull(v) Then v = "Null"
                If IsEmpty(v) Then v = "Empty"
                avTmp(i + lColOffset, j + lRowOffset) = v
            Next
            i = i + 1
        Next
        
    End If
    
    ToArray = avTmp
 
    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "gpcTable.ToArray", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Transfers part or whole of a table to sheet
'-- Prerequisites : none
'-- Invoked       : public API
'-- Args          : optional ListID, optional WithColumnKeys, optional WithRowKeys
'-- N.B           : the block this instance wrote or read before at that cell is cleared first
'                   (Me>ClearOnSheet), so a table that shrank leaves no row behind for Me>FromSheet to
'                   read back. The new extent is then kept in Me>HeightOnSheet / Me>WidthOnSheet
'----------------------------------------------------------
Public Sub ToSheet(ByRef rTopLeftCell As Range, _
    Optional ByVal bWithColumnKeys As Boolean = False, _
    Optional ByVal bWithRowKeys As Boolean = False, _
    Optional ByVal sListID As String)

    On Error GoTo ErrH:

Dim avTmp(), avOut()

    If Me.Count = 0 Then Err.Raise vbObjectError + 1000, "gpcTable.ToSheet", "Table is empty"

    avTmp = Me.ToArray(bWithColumnKeys, bWithRowKeys, sListID)
    
    '-- Transposes array
    If UBound(avTmp, 1) > 65535 Or UBound(avTmp, 2) > 65535 Then
        avOut = fmodArraysFunctions.TransposeArray(avTmp)
    Else
        avOut = Application.transpose(avTmp)
    End If

    Application.ScreenUpdating = False
    '-- Forces type-faithful keys across the cell boundary
    If bWithRowKeys Then
        Dim i As Long
        For i = 1 + IIf(bWithColumnKeys, 1, 0) To UBound(avOut, 1)
            If VarType(avOut(i, 1)) = vbString Then avOut(i, 1) = "'" & avOut(i, 1)
        Next
    End If
    '-- Clears the previous block, then writes the array and keeps its extent
    Me.ClearOnSheet rTopLeftCell
    rTopLeftCell.Resize(UBound(avOut, 1), UBound(avOut, 2)).Value2 = avOut
    cpHeightOnSheet = UBound(avOut, 1)
    cpWidthOnSheet = UBound(avOut, 2)
    Application.ScreenUpdating = True
    
    Exit Sub
 
ErrH:
    Application.ScreenUpdating = True
    fmodErrors_RaiseError Err.Number, Err.Source, "gpcTable.ToSheet", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Clears from the sheet the block this instance last wrote (Me>ToSheet) or read
'                   (Me>FromSheet), then forgets it
'-- Prerequisites : none
'-- Invoked       : Me>ToSheet ; public API
'-- Args          : rTopLeftCell - the top-left cell of that block, as passed to ToSheet / FromSheet
'-- N.B           : an instance clears only what it wrote or read (Me>HeightOnSheet, Me>WidthOnSheet). A
'                   caller that rebuilds its table at every save must read the block first, or keep its
'                   instance
'----------------------------------------------------------
Public Sub ClearOnSheet(ByRef rTopLeftCell As Range)

    On Error GoTo ErrH:

    If cpHeightOnSheet > 0 And cpWidthOnSheet > 0 Then rTopLeftCell.Resize(cpHeightOnSheet, cpWidthOnSheet).ClearContents
    cpHeightOnSheet = 0
    cpWidthOnSheet = 0

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "gpcTable.ClearOnSheet", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : loads a table from sheet
'-- Prerequisites : existing table on sheet
'-- Invoked       : Public API
'-- Args          : optional ListID, optional WithColumnKeys, optional WithRowKeys
'-- N.B           : the extent read - keys and headers included - is kept in Me>HeightOnSheet /
'                   Me>WidthOnSheet, so a table read then rewritten clears its previous block (Me>ToSheet)
'----------------------------------------------------------
Public Sub FromSheet(ByRef rTopLeftCell As Range, _
    Optional ByVal bWithColumnKeys As Boolean = False, _
    Optional ByVal bWithRowKeys As Boolean = False, _
    Optional ByVal iColumnsCount As Long)

    On Error GoTo ErrH:

Dim oSheet              As Worksheet
Dim rFirstHeadersCell   As Range, rLastHeadersCell As Range
Dim avRowKeys()         As Variant, avColumnKeys() As Variant
Dim lInitRow            As Long, lLastRow As Long
Dim lInitColumn         As Long, lLastColumn As Long
Dim lRowsCount          As Long, lColsCount As Long
Dim i                   As Long

    Set oSheet = rTopLeftCell.Parent

'---- Sets lLastColumn : the run of non-empty headers (fmodRangesFunctions)
    If iColumnsCount = 0 Then
        lLastColumn = fmodRangesFunctions.LastRunColumn(rTopLeftCell) 'its own column for single column lists
    Else
        lLastColumn = rTopLeftCell.Column + iColumnsCount - 1
    End If

'---- Sets lInitColumn
    Select Case True
    Case bWithRowKeys
        lInitColumn = rTopLeftCell.Column + 1
    Case Not bWithRowKeys
        lInitColumn = rTopLeftCell.Column
    End Select

'---- Sets lInitRow
    lInitRow = rTopLeftCell.Row + IIf(bWithColumnKeys, 1, 0)

'---- Sets lLastRow : bottom of the contiguous block = the last row before the first all-empty
'     row, within the block's own columns (fmodRangesFunctions>LastBlockRow, which states the rule)
    lLastRow = fmodRangesFunctions.LastBlockRow(oSheet, lInitRow, lInitColumn, lLastColumn)
    '-- N.B: an empty block is still loaded as one row of Empty - what this table always did, kept
    '   as is : every backup table is read through here
    If lLastRow < lInitRow Then lLastRow = lInitRow

'---- Sets lRowsCount and lColsCount
    lRowsCount = lLastRow - lInitRow + 1
    lColsCount = lLastColumn - lInitColumn + 1

'---- Keeps the extent read (keys and headers included) : nothing is read when there is no column
    If lColsCount > 0 Then
        cpHeightOnSheet = lLastRow - rTopLeftCell.Row + 1
        cpWidthOnSheet = lLastColumn - rTopLeftCell.Column + 1
    Else
        cpHeightOnSheet = 0
        cpWidthOnSheet = 0
    End If

'---- Exits if there's no data on sheet
    If lRowsCount <= 0 Or lColsCount <= 0 Then Exit Sub

    
'---- Populates avRowKeys, an array of row keys
    Select Case True
    Case bWithRowKeys
        If lInitRow = lLastRow Then
            ReDim avRowKeys(1 To 1, 1 To 1)
            avRowKeys(1, 1) = oSheet.Cells(lInitRow, rTopLeftCell.Column).Value2
        Else
            avRowKeys = oSheet.Range(oSheet.Cells(lInitRow, rTopLeftCell.Column), _
                                     oSheet.Cells(lLastRow, rTopLeftCell.Column)).Value2
        End If
    Case Not bWithRowKeys
        ReDim avRowKeys(1 To lRowsCount, 1 To 1)
        For i = 1 To lRowsCount
            avRowKeys(i, 1) = i
        Next
    End Select
    
'---- Populates avColumnKeys, an array of column keys
    Select Case True
    Case bWithColumnKeys
        Set rFirstHeadersCell = IIf(bWithRowKeys, rTopLeftCell.Offset(0, 1), rTopLeftCell)
        If rFirstHeadersCell.Offset(0, 1).Value2 = "" Then
            Set rLastHeadersCell = rFirstHeadersCell
        Else
            Set rLastHeadersCell = oSheet.Cells(rFirstHeadersCell.Row, lLastColumn)
        End If
        If rFirstHeadersCell.Address = rLastHeadersCell.Address Then
            ReDim avColumnKeys(1 To 1, 1 To 1)
            avColumnKeys(1, 1) = rFirstHeadersCell.Value2
        Else
            avColumnKeys = oSheet.Range(rFirstHeadersCell, rLastHeadersCell).Value2
        End If
    Case Not bWithColumnKeys
        ReDim avColumnKeys(1 To 1, 1 To lColsCount)
        For i = 1 To lColsCount
            avColumnKeys(1, i) = i
        Next i
    End Select

'---- Adds keys/values pairs to each list and adds each list to table
    Dim avColData() As Variant
    For i = 1 To lColsCount
        Dim vListKey As Variant
        vListKey = CStr(avColumnKeys(1, i))
        If lInitRow = lLastRow Then
            ReDim avColData(1 To 1, 1 To 1)
            avColData(1, 1) = oSheet.Cells(lInitRow, lInitColumn + i - 1).Value2
        Else
            avColData = oSheet.Range(oSheet.Cells(lInitRow, lInitColumn + i - 1), _
                                     oSheet.Cells(lLastRow, lInitColumn + i - 1)).Value2
        End If
        Me.AddNewList vListKey
        Dim sl As gpcSortableList
        Set sl = Me.GetList(vListKey)
        sl.LoadFromArraysInList avRowKeys, avColData
    Next i

'---- Populates Me.RowHeaders
    Dim vKey As Variant
    For i = 1 To UBound(avRowKeys, 1)
        vKey = avRowKeys(i, 1)
        If Not cpRowKeys.Exists(vKey) Then
            cpRowKeys.Add vKey, vKey
        End If
    Next
    
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "gpcTable.FromSheet", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Loads a whole table from arrays in one go : one bulk load per list, then the row
'                   keys at once - the array twin of Me>FromSheet
'-- Prerequisites : the table holds no list (a new or cleared table)
'-- Invoked       : Public API
'-- Args          : avRowKeys    - 1-based (n, 1) array : the row keys
'                   avColumnKeys - 1-based (1, m) array : the list IDs
'                   avValues     - 1-based (n, m) array : row i of list j
'-- N.B           : Fail-loud before anything is loaded : a table that already holds lists, arrays whose
'                   shapes do not match, or a row key given twice raise. Me>FromSheet lets a duplicate
'                   key through silently ; this one does not copy that
'----------------------------------------------------------
Public Sub FromArrays( _
    ByRef avRowKeys As Variant, _
    ByRef avColumnKeys As Variant, _
    ByRef avValues As Variant)

    On Error GoTo ErrH:

Dim dctKeys     As gpcDictionary
Dim avColData() As Variant
Dim sListID     As String
Dim lRows       As Long
Dim lCols       As Long
Dim i           As Long
Dim j           As Long

'---- The contract, checked before anything is loaded
    If Me.Count > 0 Then _
        Err.Raise vbObjectError + 1008, "gpcTable.FromArrays", "The table already holds lists : load into a new or cleared table"
    If LBound(avRowKeys, 1) <> 1 Or LBound(avColumnKeys, 2) <> 1 _
       Or LBound(avValues, 1) <> 1 Or LBound(avValues, 2) <> 1 Then _
        Err.Raise vbObjectError + 1009, "gpcTable.FromArrays", "The arrays must be 1-based"
    lRows = UBound(avRowKeys, 1)
    lCols = UBound(avColumnKeys, 2)
    If UBound(avValues, 1) <> lRows Or UBound(avValues, 2) <> lCols Then _
        Err.Raise vbObjectError + 1009, "gpcTable.FromArrays", _
            "The values array is (" & UBound(avValues, 1) & ", " & UBound(avValues, 2) & ") : (" & _
            lRows & ", " & lCols & ") expected from the keys"
    Set dctKeys = New gpcDictionary
    For i = 1 To lRows
        If dctKeys.Exists(avRowKeys(i, 1)) Then _
            Err.Raise vbObjectError + 1016, "gpcTable.FromArrays", "Row key '" & avRowKeys(i, 1) & "' given twice"
        dctKeys.Add avRowKeys(i, 1), avRowKeys(i, 1)
    Next i

'---- One bulk load per list (LoadFromArraysInList copies the arrays : the column buffer is reused)
    ReDim avColData(1 To lRows, 1 To 1)
    For j = 1 To lCols
        sListID = CStr(avColumnKeys(1, j))
        For i = 1 To lRows
            avColData(i, 1) = avValues(i, j)
        Next i
        Me.AddNewList sListID
        Me.GetList(sListID).LoadFromArraysInList avRowKeys, avColData
    Next j

'---- The row keys, in the lists' order
    Set cpRowKeys = dctKeys

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "gpcTable.FromArrays", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Independent deep copy of the table (lists, values, order, sort modes, shared row keys).
'                   Mutating the source afterwards leaves the clone untouched. Used for the formatting snapshot (undo).
'-- Prerequisites : none
'-- Invoked       : public API
'-- Returns       : a new gpcTable
'----------------------------------------------------------
Public Function Clone() As gpcTable

    On Error GoTo ErrH:

Dim gpcCln          As gpcTable
Dim gpcClonedList   As gpcSortableList
Dim sOriginalID     As String
Dim i               As Long

    Set gpcCln = New gpcTable

    For i = 1 To Me.Count
        sOriginalID = Me.GetList(i).ListID
        '-- gpcSortableList.Clone forbids reusing the source ID while the source is in a table (collision guard) :
        '-- clones under a temporary ID and renames it back to its real ID before adding it to the new table.
        Set gpcClonedList = Me.GetList(i).Clone(sOriginalID & "_cloning")
        gpcClonedList.ListID = sOriginalID
        gpcCln.AddExistingList gpcClonedList
    Next

    Set Clone = gpcCln

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "gpcTable.Clone", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Sorts all lists in table
'-- Prerequisites : none
'-- Invoked       : public API
'-- Args          : optional sort mode as peFCT_SLISTS_SORTING
'----------------------------------------------------------
Public Sub Sort(Optional ByVal emxSORTINGMODE As peFCT_SLISTS_SORTING = peFCT_SLISTS_SORTING_BYKEYS)
    
    On Error GoTo ErrH:

Dim gpcSLst     As gpcSortableList
Dim avOrder()
Dim i           As Long

    If emxSORTINGMODE = peFCT_SLISTS_SORTING_BYVALUES Then
      Err.Raise -45873980, "gpcSortableList.Sort", "Impossible to sort a table by list values. Choose 'Sort by list' or 'Sort by original index'"
    End If

    If cpRowKeys.Count <= 1 Then Exit Sub

    AssertAligned "Sort"

    Set gpcSLst = Me.GetList(1)

'---- Sorts first list and gets new ordering in an array
    avOrder = gpcSLst.SortInList(emxSORTINGMODE)

'---- Applies new ordering to other lists
    For i = 2 To Me.Count
        Set gpcSLst = Me.GetList(i)
        gpcSLst.ApplyRowOrder avOrder, emxSORTINGMODE
    Next

'---- Sorts RowsKeys : the exported array may hold spare rows beyond the list's Count
    Dim tmpDict As New gpcDictionary
    Dim avTmp()
    avTmp = gpcSLst.ExportKeys
    For i = 1 To gpcSLst.Count
        tmpDict.Add avTmp(i, 1), avTmp(i, 1)
    Next
    Set cpRowKeys = tmpDict

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "gpcTable.Sort", Err.Description, Erl
    
End Sub

'----------------------------------------------------------
'-- Purpose       : identifies if all lists in table are sorted the same way
'-- Prerequisites : fmodArraysFunctions module
'-- Invoked       : public API
'-- Args          : none
'-- Returns       : boolean
'----------------------------------------------------------
Public Function AllListsSortedBySameMode() As Boolean
    
    On Error GoTo ErrH:

Dim iRefSortingMode As Integer
Dim i               As Long

    If Me.Count = 0 Then
        AllListsSortedBySameMode = False
        Exit Function
    End If

    iRefSortingMode = Me.GetList(1).sortMode    'PULL : each list's own sortMode is the
                                                'single source - the pushed registry is gone
    For i = 2 To Me.Count
        If Me.GetList(i).sortMode <> iRefSortingMode Then
            AllListsSortedBySameMode = False
            Exit Function
        End If
    Next i

    AllListsSortedBySameMode = True
    
    Exit Function
        
ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "gpcTable.AllListsSortedBySameMode", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Resolves a list reference (numeric index or string ID) to the
'                   list's string key.
'-- Prerequisites : none
'-- Invoked       : public API
'-- Args          : vListIndexOrID - a list index (Integer/Long) or a list ID (String)
'-- Returns       : the list's string key
'----------------------------------------------------------
Private Function ResolveListKey(ByVal vListIndexOrID As Variant) As String
    If TypeName(vListIndexOrID) = "Integer" Or TypeName(vListIndexOrID) = "Long" Then
        ResolveListKey = ListsKeys(CLng(vListIndexOrID))
    Else
        ResolveListKey = CStr(vListIndexOrID)
    End If
End Function

'----------------------------------------------------------
'-- Purpose       : Fail-loud alignment check : every list must hold exactly one value per shared row key.
'                   A misaligned table would otherwise surface later as a cryptic #9/#13 error deep
'                   in Sort/ApplyRowOrder/ToArray, far from the cause.
'-- Prerequisites : none
'-- Invoked       : Me>Sort, >ToArray
'-- Args          : caller name for the error source
'----------------------------------------------------------
Private Sub AssertAligned(ByVal sCallerName As String)

    On Error GoTo ErrH:

Dim gpcSLst As gpcSortableList
Dim i       As Long

    For i = 1 To Me.Count
        Set gpcSLst = Me.GetList(i)
        If gpcSLst.Count <> cpRowKeys.Count Then _
            Err.Raise vbObjectError + 1004, "gpcTable." & sCallerName, _
                "Table misaligned : list '" & gpcSLst.ListID & "' has " & gpcSLst.Count & _
                " row(s), expected " & cpRowKeys.Count & " (shared row keys count)."
    Next

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "gpcTable.AssertAligned", Err.Description, Erl

End Sub


'----------------------------------------------------------
' Events (Class)
'----------------------------------------------------------

Private Sub Class_Initialize()
    #If mxDEBUG Then
    plGpcTableInstances = plGpcTableInstances + 1
    #End If
    Set ciTable = New gpcDictionary
    Set cpRowKeys = New gpcDictionary
End Sub

Private Sub Class_Terminate()
    #If mxDEBUG Then
    plGpcTableInstances = plGpcTableInstances - 1
    #End If
End Sub
