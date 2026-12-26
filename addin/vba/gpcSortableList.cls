VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "gpcSortableList"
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
' Class name    :   gpcSortableList
' Hierarchy     :   None
' Purpose       :   Wrapper for SortedList type. Adds an enumerable array of list items to the type
' Depends on    :   gpcTable, fmodArraysFunctions
'
'------------------------------------------------------------------------------


'--------------------------------------
' Enumerations
'--------------------------------------
' Public Enum peFCT_SLISTS_SORTING                                                      : list sort modes
'--------------------------------------

'--------------------------------------
' Properties
'--------------------------------------
' Count                                 Long                                Read-Only   : number of items in the list
' ListID                                String                              Read-Write  : the list's ID (its key in a parent table)
' Item(vKey)                            Variant                             Read-Write  : value for a key ; the class default member
' BelongsToTable                        Boolean                             Read-Only   : the list belongs to a table (Friend Let ; drives the alignment guards)
' AutoSort                              Boolean                             Read-Write  : auto-resort on Add (forbidden on a table list)
' sortMode                              peFCT_SLISTS_SORTING                Read-Only   : the current sort mode
'--------------------------------------

'--------------------------------------
' Methods
'--------------------------------------
' Public  Add                         (ByVal vKey As Variant, ByVal vValue As Variant)  : adds a key / value pair
' Friend  AddInList                   (ByVal vKey As Variant, ByVal vValue As Variant)  : adds a key and its value on behalf of the owning gpcTable
' Public  Clear                       ()                                                : empties a standalone list (forbidden on a table list)
' Public  Contains                    (ByVal vKey As Variant) As Boolean                : True if the key exists
' Public  ContainsKey                 (ByVal vKey As Variant) As Boolean                : True if the key exists
' Public  ContainsValue               (ByVal vValue As Variant) As Boolean              : True if the value exists
' Public  GetByIndex                  (ByVal lIndex As Long) As Variant                 : value at a 1-based index
' Public  GetKey                      (ByVal lIndex As Long) As Variant                 : key at a 1-based index
' Public  IndexOfKey                  (ByVal vKey As Variant) As Long                   : 1-based index of a key (-1 if absent)
' Public  IndexOfValue                (ByVal vValue As Variant) As Long                 : 1-based index of a value (-1 if absent)
' Public  Remove                      (ByVal vKey As Variant)                           : removes the entry for a key
' Public  RemoveAt                    (ByVal lKeyIndex As Long)                         : removes the entry at an index
' Public  SetByIndex                  (ByVal lKeyIndex As Long, ByVal vValue As Variant): replaces the value at an index
' Public  Clone                       (ByVal sNewListID As String) As gpcSortableList   : deep copy under a new list ID
' Public  LoadFromArrays              (ByRef avRowsKeys As Variant, _
'                                      ByRef avColumnValues As Variant)                 : loads keys / values from 2D arrays
' Public  ExportValues                (Optional ByVal bSortedOnKeys As Boolean = False) _
'                                                                            As Variant : the values as a 2D array
' Public  ExportKeys                  (Optional ByVal bSortedOnKeys As Boolean = False) _
'                                                                            As Variant : the keys as a 2D array
' Public  Sort                        (Optional ByVal emxSORTMODE As _
'                                      peFCT_SLISTS_SORTING = peFCT_SLISTS_SORTING_BYKEYS, _
'                                      Optional ByVal bResetIndexes As Boolean = False, _
'                                      Optional ByVal iORDERINGMODE As Integer = 0)     : sorts a standalone list (refused on a table list -> gpcTable.Sort)'
' Friend  SortInList                  (Optional ByVal emxSORTMODE As _
'                                      peFCT_SLISTS_SORTING = peFCT_SLISTS_SORTING_BYKEYS, _
'                                      Optional ByVal bResetIndexes As Boolean = False, _
'                                      Optional ByVal iORDERINGMODE As Integer = 0)     : sort without table coordination (gpcTable.Sort + internal re-sorts)
' Friend  ClearInList                 ()                                                : clears this list only (no table coordination)
' Private KeyIndexKey                 (ByVal vKey As Variant) As String                 : the typed key of the lookup index ('S' + text or 'N' + number)
' Private RebuildKeyIndex             ()                                                : rebuilds the key -> position index from the keys array
' Friend  RemoveAtInList              (ByVal lKeyIndex As Long)                         : trims this list only (no table coordination)
' Friend  RemoveKeysInList            (ByVal dctKeys As Object)                         : trims this list of a set of keys, in one pass (no table coordination)
' Friend  RenameKeysInList            (ByVal dctOldToNew As Object)                     : renames a set of keys of this list in place, in one pass (no table coordination)
' Friend  LoadFromArraysInList        (ByRef avRowsKeys As Variant, _
'                                      ByRef avColumnValues As Variant)                 : loads keys and values on behalf of the owning gpcTable
' Friend  ApplyRowOrder               (ByRef avNewOrder(), _
'                                      ByVal emxSORTINGMODE As peFCT_SLISTS_SORTING)    : applies an external row order (table-driven sort)
' Friend  ResetIndexes                ()                                                : resets the original-index array to 1..Count
'
' Helper (private) :
' Private QuickSort                   (ByRef avArr() As Variant, _
'                                      ByVal lFirst As Long, _
'                                      ByVal lLast As Long, _
'                                      Optional ByVal sortMode As Long = 0)             : in-place quicksort of the parallel key/value/index arrays
'--------------------------------------

Option Explicit
Option Base 1

' Class properties variables
Private cpCount                         As Long
Private cpListID                        As String
Private cpBelongsToTable                As Boolean
Private cpAutoSort                      As Boolean
Private cpSortMode                      As peFCT_SLISTS_SORTING

' Class variables
Private cavKeys()                       As Variant
Private cavValues()                     As Variant
Private cavOriginalIndexes()            As Variant
'---- Key -> position index : avoids Application.Match, a COM round-trip marshalling the
'     whole key array on every lookup (O(n^2) in marshalled volume on large lists)
Private cdctKeyIndex                    As gpcDictionary

'----------------------------------------------------------
' Public enumerations
'----------------------------------------------------------
Public Enum peFCT_SLISTS_SORTING
    peFCT_SLISTS_SORTING_BYKEYS = 1
    peFCT_SLISTS_SORTING_BYVALUES = 2
    peFCT_SLISTS_SORTING_BYORIGINALORDER = 3
End Enum


'----------------------------------------------------------
' Properties
'----------------------------------------------------------

''''''''''''''
' Count
''''''''''''''
Public Property Get Count() As Long
    'ensures cpCount is initialized when cloning list
    If Not fmodArraysFunctions.IsArrayEmpty(cavKeys) Then
        If cpCount = 0 Then cpCount = UBound(cavKeys, 1)
    End If
    Count = cpCount
End Property

''''''''''''''
' ListID
''''''''''''''
Public Property Get ListID() As String
    ListID = cpListID
End Property

Public Property Let ListID(ByVal sListID As String)
    cpListID = sListID
End Property

''''''''''''''
' Item
''''''''''''''
Public Property Get Item(ByVal vKey As Variant) As Variant
    
    On Error GoTo ErrH:
    
Dim lRowIndex As Long
    
    lRowIndex = Me.IndexOfKey(vKey)
    If lRowIndex < 1 Then Err.Raise -986916309, "gpcSortableList.Item(Get)", "Key does not exist : " & CStr(vKey)
    
    If IsObject(cavValues(lRowIndex, 1)) Then
        Set Item = cavValues(lRowIndex, 1)
    Else
        Item = Me.GetByIndex(lRowIndex)
    End If
    
    Exit Property

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "gpcSortableList.Item(Get)", Err.Description, Erl

End Property

Public Property Set Item(ByVal vKey As Variant, ByVal vValue As Variant)
Attribute Item.VB_UserMemId = 0

    On Error GoTo ErrH:

Dim lRowIndex As Long
    
    lRowIndex = Me.IndexOfKey(vKey)
    If lRowIndex >= 1 Then
        Set cavValues(lRowIndex, 1) = vValue
    Else
        Add vKey, vValue
    End If
    
    Exit Property

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "gpcSortableList.Item(Set)", Err.Description, Erl

End Property

Public Property Let Item(ByVal vKey As Variant, ByVal vValue As Variant)

    On Error GoTo ErrH:

Dim lRowIndex As Long
    
    lRowIndex = Me.IndexOfKey(vKey)
    If lRowIndex >= 1 Then
        cavValues(lRowIndex, 1) = vValue
    Else
        Add vKey, vValue
    End If

    Exit Property

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "gpcSortableList.Item(Let)", Err.Description, Erl

End Property

''''''''''''''
' BelongsToTable
''''''''''''''
Public Property Get BelongsToTable() As Boolean
    BelongsToTable = cpBelongsToTable
End Property

Friend Property Let BelongsToTable(ByVal bBelongs As Boolean)
    cpBelongsToTable = bBelongs
End Property

''''''''''''''
' AutoSort
''''''''''''''
Public Property Get AutoSort() As Boolean
    AutoSort = cpAutoSort
End Property

Public Property Let AutoSort(ByVal bAutoSort As Boolean)
    '-- On a table list, AutoSort would re-order this list on every Add while
    '   RowsHeaders keeps insertion order -> misaligned table. Use gpcTable.Sort.
    If bAutoSort And cpBelongsToTable Then _
        Err.Raise vbObjectError + 1010, "gpcSortableList.AutoSort", _
            "List '" & cpListID & "' belongs to a table : AutoSort would misalign it. Use gpcTable.Sort."
    cpAutoSort = bAutoSort
End Property

''''''''''''''
' SortMode
''''''''''''''
Public Property Get sortMode() As peFCT_SLISTS_SORTING
    sortMode = cpSortMode
End Property


'----------------------------------------------------------
' Methods
'----------------------------------------------------------

'----------------------------------------------------------
'-- Purpose       : Adds vKey/Values to List
'-- Prerequisites : none
'-- Invoked       : Me>Item ; gpcTable>AddToList
'-- Args          : vKey as Variant, vValue as Variant
'----------------------------------------------------------
Public Sub Add(ByVal vKey As Variant, ByVal vValue As Variant)

    '-- Guarded like Clear / Sort : a solo Add on a table list would misalign the table
    If cpBelongsToTable Then _
        Err.Raise vbObjectError + 1014, "gpcSortableList.Add", _
            "List '" & cpListID & "' belongs to a table : adding to it alone would misalign the table. Use gpcTable.AddToList."

    AddInList vKey, vValue

End Sub

'----------------------------------------------------------
'-- Purpose       : Adds a key and its value on behalf of the owning gpcTable
'-- Prerequisites : the key must not be in the list yet - a duplicate raises
'-- Invoked       : Me>Add ; gpcTable>AddToList, >Item
'-- Args          : vKey - the row key ; vValue - its value
'-- N.B           : the twin of Add, reserved to the table. The three parallel arrays grow by
'                   doubling, so that a long load does not redim at every row
'----------------------------------------------------------
Friend Sub AddInList(ByVal vKey As Variant, ByVal vValue As Variant)
    
    On Error GoTo ErrH:

    If IndexOfKey(vKey) >= 1 Then Err.Raise -2344753, "gpcSortableList.AddInList", "Key already exists"
    cpCount = cpCount + 1
    
    Dim lGrow As Long
    If cpCount = 1 Then
        ReDim cavKeys(1, 1)
        ReDim cavValues(1, 1)
        ReDim cavOriginalIndexes(1, 1)
    ElseIf cpCount > UBound(cavKeys, 1) Then
        lGrow = UBound(cavKeys, 1)
        fmodArraysFunctions.Redim2DDim1 cavKeys, lGrow
        fmodArraysFunctions.Redim2DDim1 cavValues, lGrow
        fmodArraysFunctions.Redim2DDim1 cavOriginalIndexes, lGrow
    End If
    
    cavKeys(cpCount, 1) = vKey
    If IsObject(vValue) Then
        Set cavValues(cpCount, 1) = vValue
    Else
        cavValues(cpCount, 1) = vValue
    End If
    cavOriginalIndexes(cpCount, 1) = cpCount
    
    '-- Keeps the index in sync ; rebuilding here would make every Add O(n) again
    If Not cdctKeyIndex Is Nothing Then cdctKeyIndex(KeyIndexKey(vKey)) = cpCount
    
    If cpAutoSort Then Sort cpSortMode
    
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "gpcSortableList.Add", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Deletes all SortedList items
'-- Prerequisites : none
'-- Invoked       : public API
'-- Args          : None
'----------------------------------------------------------
Public Sub Clear()
    
    On Error GoTo ErrH:

    '-- Clearing one list of a table would break the alignment invariant (the
    '   other lists and RowsHeaders keep their rows). Use gpcTable.ClearRows to
    '   empty every row, gpcTable.RemoveList to drop this column, or RemoveAt /
    '   gpcTable.RemoveRow for single rows.
    If cpBelongsToTable Then _
        Err.Raise vbObjectError + 1011, "gpcSortableList.Clear", _
            "List '" & cpListID & "' belongs to a table : clearing it alone would misalign the table. Use gpcTable.ClearRows / RemoveList / RemoveRow."

    ClearInList

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "gpcSortableList.Clear", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Clears this list only, no table coordination. Called by
'                   gpcTable.ClearRows on each list (same pattern as
'                   RemoveAt / RemoveAtInList).
'-- Prerequisites : none
'-- Invoked       : Me>Clear ; gpcTable>ClearRows
'-- Args          : none
'----------------------------------------------------------
Friend Sub ClearInList()

    On Error GoTo ErrH:

    Erase cavKeys
    Erase cavValues
    Erase cavOriginalIndexes
    cpCount = 0

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "gpcSortableList.ClearInList", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Does list contains Key ?
'-- Prerequisites : none
'-- Invoked       : public API
'-- Args          : Key as Variant
'-- Returns       : Boolean
'----------------------------------------------------------
Public Function Contains(ByVal vKey As Variant) As Boolean
    
    On Error GoTo ErrH:

    Contains = (IndexOfKey(vKey) >= 0)
    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "gpcSortableList.Contains", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Does list contains Key ?
'-- Prerequisites : none
'-- Invoked       : gpcTable>RemoveRow
'-- Args          : Key as Variant
'-- Returns       : Boolean
'----------------------------------------------------------
Public Function ContainsKey(ByVal vKey As Variant) As Boolean
    
    On Error GoTo ErrH:

    ContainsKey = (IndexOfKey(vKey) >= 0)
    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "gpcSortableList.ContainsKey", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Does list contains Value ?
'-- Prerequisites : none
'-- Invoked       : public API
'-- Args          : Value as Variant
'-- Returns       : Boolean
'----------------------------------------------------------
Public Function ContainsValue(ByVal vValue As Variant) As Boolean
    
    On Error GoTo ErrH:

    ContainsValue = (IndexOfValue(vValue) >= 0)
    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "gpcSortableList.ContainsValue", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Returns Value at lIndex
'-- Prerequisites : none
'-- Invoked       : gpcTable>RenameList
'-- Args          : Index as Long
'-- Returns       : Value as Variant
'----------------------------------------------------------
Public Function GetByIndex(ByVal lIndex As Long) As Variant

    On Error GoTo ErrH:

    If lIndex < 1 Or lIndex > cpCount Then Err.Raise 97070707, "gpcSortableList.GetByIndex", "Index out of bounds"
    
    If IsObject(cavValues(lIndex, 1)) Then
        Set GetByIndex = cavValues(lIndex, 1)
    Else
        GetByIndex = cavValues(lIndex, 1)

        If VarType(GetByIndex) = vbString Then
            If GetByIndex = "Empty" Then
                GetByIndex = Empty
            ElseIf GetByIndex = "Null" Then
                GetByIndex = Null
            End If
        End If
    End If
    
    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "gpcSortableList.GetByIndex", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Returns Key at specified Index
'-- Prerequisites : none
'-- Invoked       : gpcTable>AddExistingList, RenameList
'-- Args          : Index as Long
'-- Returns       : Key as Variant
'----------------------------------------------------------
Public Function GetKey(ByVal lIndex As Long) As Variant

    On Error GoTo ErrH:

    If lIndex < 1 Or lIndex > cpCount Then Err.Raise 97070707, "gpcSortableList.GetKey", "Index out of bounds"
    
    GetKey = cavKeys(lIndex, 1)
    
    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "gpcSortableList.GetKey", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Returns index of key
'-- Prerequisites : none
'-- Invoked       : Me>Add, Contains, ContainsKey, Remove ; gpcTable>RemoveRow
'-- Args          : key as Variant
'-- Returns       : Index as Long
'----------------------------------------------------------
Public Function IndexOfKey(ByVal vKey As Variant) As Long

    On Error GoTo ErrH:

Dim sIdxKey As String
Dim lPos    As Long

    If fmodArraysFunctions.IsArrayEmpty(cavKeys) Then
        IndexOfKey = -1
        Exit Function
    End If

    If cdctKeyIndex Is Nothing Then RebuildKeyIndex
    sIdxKey = KeyIndexKey(vKey)

    If cdctKeyIndex.Exists(sIdxKey) Then
        lPos = cdctKeyIndex(sIdxKey)
    '-- Self-healing : Sort / Remove / Clear leave stale positions. Checking the key actually
    '   sitting there detects it, so only Add has to keep the index in sync explicitly.
        If lPos >= 1 And lPos <= cpCount Then
            If KeyIndexKey(cavKeys(lPos, 1)) = sIdxKey Then
                IndexOfKey = lPos
                Exit Function
            End If
        End If
        RebuildKeyIndex
        If cdctKeyIndex.Exists(sIdxKey) Then IndexOfKey = cdctKeyIndex(sIdxKey) Else IndexOfKey = -1
        Exit Function
    End If

    IndexOfKey = -1

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "gpcSortableList.IndexOfKey", Err.Description, Erl

End Function

'-- Index key : the "S" / "N" prefix keeps a String key distinct from its numeric equivalent,
'   exactly as Application.Match does in exact mode ; CStr normalises Integer / Long / Double.
'----------------------------------------------------------
'-- Purpose       : The typed key of the lookup index : 'S' for a text key, 'N' for a number
'-- Prerequisites : none
'-- Invoked       : Me>AddInList, >IndexOfKey, >RebuildKeyIndex
'-- Args          : vKey - the row key
'-- Returns       : the key as the index stores it
'-- N.B           : the prefix keeps the number 25 and the text '25' apart - a dictionary would
'                   otherwise collide them
'----------------------------------------------------------
Private Function KeyIndexKey(ByVal vKey As Variant) As String
    If VarType(vKey) = vbString Then
        KeyIndexKey = "S" & vKey
    Else
        KeyIndexKey = "N" & CStr(vKey)
    End If
End Function

'-- (Re)builds the whole index from cavKeys. Duplicate keys cannot occur : Add forbids them.
'----------------------------------------------------------
'-- Purpose       : Rebuilds the key to position index from the keys array
'-- Prerequisites : cavKeys holds the current keys
'-- Invoked       : Me>IndexOfKey
'-- Args          : none
'-- N.B           : rebuilt on demand rather than maintained : a sort or a removal moves every
'                   position at once
'----------------------------------------------------------
Private Sub RebuildKeyIndex()
    Dim i As Long
    Set cdctKeyIndex = New gpcDictionary
    If cpCount = 0 Then Exit Sub
    If fmodArraysFunctions.IsArrayEmpty(cavKeys) Then Exit Sub
    For i = 1 To cpCount
        cdctKeyIndex(KeyIndexKey(cavKeys(i, 1))) = i
    Next i
End Sub

'----------------------------------------------------------
'-- Purpose       : Returns of first occurence of value
'-- Prerequisites : none
'-- Invoked       : Me>ContainsValue
'-- Args          : value as Variant
'----------------------------------------------------------
Public Function IndexOfValue(ByVal vValue As Variant) As Long
    
    On Error GoTo ErrH:

Dim vRowIndex As Variant
Dim i As Long
    
    IndexOfValue = -1
    If fmodArraysFunctions.IsArrayEmpty(cavValues) Then Exit Function
    For i = 1 To cpCount
        If Not IsObject(cavValues(i, 1)) Then
            If cavValues(i, 1) = vValue Then
                IndexOfValue = i
                Exit Function
            End If
        End If
    Next i
    
    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "gpcSortableList.IndexOfValue", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Removes Item at specified Key
'-- Prerequisites : none
'-- Invoked       : public API
'-- Args          : Key as Variant
'----------------------------------------------------------
Public Sub Remove(ByVal vKey As Variant)
    
    On Error GoTo ErrH:

Dim i As Long
    
    i = IndexOfKey(vKey)
    If i = -1 Then Err.Raise -986916309, "gpcSortableList.Remove", "Key does not exist : " & CStr(vKey)
    RemoveAt i          'table-list refusal lives there ; RowsHeaders upkeep = gpcTable.RemoveRow's job
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "gpcSortableList.Remove", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Removes Item at specified Index
'-- Prerequisites : none
'-- Invoked       : Me>Remove
'-- Args          : Index as Long
'----------------------------------------------------------
Public Sub RemoveAt(ByVal lKeyIndex As Long)

    On Error GoTo ErrH:

    If lKeyIndex < 1 Or lKeyIndex > cpCount Then Err.Raise 97070707, "gpcSortableList.RemoveAt", "Index out of bounds"

    '-- On a table list, trimming one column alone breaks the alignment invariant. The coordinated route is
    '   gpcTable.RemoveRow, explicitly, from the caller
    If cpBelongsToTable Then _
        Err.Raise vbObjectError + 1013, "gpcSortableList.RemoveAt", _
            "List '" & cpListID & "' belongs to a table : removing a row from it alone would misalign the table. Use gpcTable.RemoveRow."

    RemoveAtInList lKeyIndex
    
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "gpcSortableList.RemoveAt", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Trims this list only, no table coordination
'                   Not to be called directly on a table list (use RemoveAt / gpcTable.RemoveRow)
'-- Prerequisites : none
'-- Invoked       : public API
'-- Args          : key index
'----------------------------------------------------------
Friend Sub RemoveAtInList(ByVal lKeyIndex As Long)

    On Error GoTo ErrH:

Dim i As Long

    If lKeyIndex < 1 Or lKeyIndex > cpCount Then Err.Raise 97070707, "gpcSortableList.RemoveAtInList", "Index out of bounds"

    For i = lKeyIndex To cpCount - 1
        cavKeys(i, 1) = cavKeys(i + 1, 1)
        cavValues(i, 1) = cavValues(i + 1, 1)
        cavOriginalIndexes(i, 1) = cavOriginalIndexes(i + 1, 1)
    Next i

    cpCount = cpCount - 1

    If cpCount = 0 Then
        Erase cavKeys
        Erase cavValues
        Erase cavOriginalIndexes
    Else
        '-- Original indexes must stay a compact 1..cpCount permutation (else Sort -> ApplyRowOrder #9).
        If Not fmodArraysFunctions.IsArrayEmpty(cavOriginalIndexes) Then ResetIndexes
    End If

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "gpcSortableList.RemoveAtInList", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Trims this list of a set of keys, in one compaction pass
'                   Not to be called directly on a table list (use gpcTable.RemoveRows)
'-- Prerequisites : dctKeys holds the keys to drop as its keys (values ignored)
'-- Invoked       : gpcTable>RemoveRows
'-- Args          : dctKeys - the keys to drop ; a key absent from this list is ignored
'-- N.B           : one pass whatever the count. Row by row, RemoveAtInList would shift the tail and have
'                   the whole key index rebuilt at each lookup, which freezes Excel on thousands of rows
'----------------------------------------------------------
Friend Sub RemoveKeysInList(ByVal dctKeys As Object)

    On Error GoTo ErrH:

Dim i As Long, w As Long

    If cpCount = 0 Then Exit Sub

    For i = 1 To cpCount
        If Not dctKeys.Exists(cavKeys(i, 1)) Then
            w = w + 1
            If w <> i Then
                cavKeys(w, 1) = cavKeys(i, 1)
                cavValues(w, 1) = cavValues(i, 1)
                cavOriginalIndexes(w, 1) = cavOriginalIndexes(i, 1)
            End If
        End If
    Next i
    If w = cpCount Then Exit Sub                'none of the set in this list

    cpCount = w
    Set cdctKeyIndex = Nothing                  'rebuilt once, at the next lookup (Me>IndexOfKey)

    If cpCount = 0 Then
        Erase cavKeys
        Erase cavValues
        Erase cavOriginalIndexes
    Else
        '-- Original indexes must stay a compact 1..cpCount permutation (else Sort -> ApplyRowOrder #9)
        If Not fmodArraysFunctions.IsArrayEmpty(cavOriginalIndexes) Then ResetIndexes
    End If

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "gpcSortableList.RemoveKeysInList", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Renames a set of keys of this list in place, in one pass : values and original
'                   indexes stay where they are, so the lists of a table stay aligned
'                   Not to be called directly on a table list (use gpcTable.RenameRows)
'-- Prerequisites : dctOldToNew maps old keys (its keys) to new keys (its items) ; the owning table
'                   has checked the contract (gpcTable>RenameRows)
'-- Invoked       : gpcTable>RenameRows
'-- Args          : dctOldToNew - old key -> new key ; an old key absent from this list is ignored
'-- N.B           : the twin of Me>RemoveKeysInList. The key index is dropped, and rebuilt once at the
'                   next lookup (Me>IndexOfKey). The list may not be sorted on its keys any more : the
'                   owning table is sorted before it is written
'----------------------------------------------------------
Friend Sub RenameKeysInList(ByVal dctOldToNew As Object)

    On Error GoTo ErrH:

Dim i As Long

    If cpCount = 0 Then Exit Sub

    For i = 1 To cpCount
        If dctOldToNew.Exists(cavKeys(i, 1)) Then cavKeys(i, 1) = dctOldToNew(cavKeys(i, 1))
    Next i
    Set cdctKeyIndex = Nothing 'rebuilt once, at the next lookup (Me>IndexOfKey)

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "gpcSortableList.RenameKeysInList", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Replaces value at specified lKeyIndex by given Value
'-- Prerequisites : none
'-- Invoked       : public API
'-- Args          : lKeyIndex as Long, Value as Variant
'----------------------------------------------------------
Public Sub SetByIndex(ByVal lKeyIndex As Long, ByVal vValue As Variant)

    On Error GoTo ErrH:

    If lKeyIndex < 1 Or lKeyIndex > cpCount Then Err.Raise 97070707, "gpcSortableList.SetByIndex", "Index out of bounds"
    cavValues(lKeyIndex, 1) = vValue
    
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "gpcSortableList.SetByIndex", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Clones list
'-- Prerequisites : none
'-- Invoked       : gpcTable>Clone
'-- Args          : new list ID as String
'-- Returns       : cloned list as gpcSortableList
'----------------------------------------------------------
Public Function Clone(ByVal sNewListID As String) As gpcSortableList
    
    On Error GoTo ErrH:

Dim newList As New gpcSortableList
Dim avK()   As Variant, avV() As Variant
Dim i       As Long
    
    If cpBelongsToTable Then
        '-- N.B. : Err.Raise Source must be a String ; passing Me would itself crash (#13)
        If sNewListID = Me.ListID Then Err.Raise -23457789, "gpcSortableList.Clone", "New list ID must be different from cloned list ID"
    End If

    If cpCount > 0 Then
        '-- Copies bounded to cpCount, the logical count : since the growth rework the
        '   internal arrays can be larger (geometric growth ; removals do not shrink).
        '   Handing them raw to LoadFromArrays gave the clone a ghost tail of Empty rows
        ReDim avK(1 To cpCount, 1 To 1)
        ReDim avV(1 To cpCount, 1 To 1)
        For i = 1 To cpCount
            avK(i, 1) = cavKeys(i, 1)
            If IsObject(cavValues(i, 1)) Then
                Set avV(i, 1) = cavValues(i, 1)
            Else
                avV(i, 1) = cavValues(i, 1)
            End If
        Next i

        '-- Load first, then sort : the previous order sorted an empty clone (no-op),
        '   silently dropping the requested ordering.
        newList.LoadFromArrays avK, avV
    End If

    With newList
        .ListID = sNewListID
        .AutoSort = Me.AutoSort
        If Me.sortMode <> peFCT_SLISTS_SORTING_BYORIGINALORDER Then .Sort Me.sortMode
    End With
    
    Set Clone = newList
    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "gpcSortableList.Clone", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Loads list from 2D arrays
'-- Prerequisites : none
'-- Invoked       : Me>Clone ; gpcTable>FromSheet
'-- Args          : 2D array of rows keys, 2D array of column values
'----------------------------------------------------------
Public Sub LoadFromArrays( _
    ByRef avRowsKeys As Variant, _
    ByRef avColumnValues As Variant)

    If cpBelongsToTable Then _
        Err.Raise vbObjectError + 1015, "gpcSortableList.LoadFromArrays", _
            "List '" & cpListID & "' belongs to a table : bulk-loading it alone would misalign the table."

    LoadFromArraysInList avRowsKeys, avColumnValues

End Sub

'----------------------------------------------------------
'-- Purpose       : Loads keys and values in one go, on behalf of the owning gpcTable
'-- Prerequisites : both arrays are 1-based and carry the same number of rows
'-- Invoked       : Me>LoadFromArrays ; gpcTable>FromSheet
'-- Args          : avRowsKeys - the keys ; avColumnValues - their values
'-- N.B           : the original indexes are renumbered 1 to n, and the list sorts itself again
'                   when AutoSort is on
'----------------------------------------------------------
Friend Sub LoadFromArraysInList( _
    ByRef avRowsKeys As Variant, _
    ByRef avColumnValues As Variant)

    On Error GoTo ErrH:
  
Dim i As Long
  
    cavKeys = avRowsKeys
    cavValues = avColumnValues
    cpCount = UBound(avRowsKeys, 1)
    ReDim cavOriginalIndexes(1 To cpCount, 1 To 1)
    For i = 1 To cpCount
        cavOriginalIndexes(i, 1) = i
    Next i
    If cpAutoSort Then Sort peFCT_SLISTS_SORTING_BYKEYS
    
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "gpcSortableList.LoadFromArraysInList", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Exports values
'-- Prerequisites : none
'-- Invoked       : gpcTable>ToArray
'-- Args          : sort as boolean
'-- Returns       : 2D array of values
'----------------------------------------------------------
Public Function ExportValues(Optional ByVal bSortedOnKeys As Boolean = False) As Variant

    On Error GoTo ErrH:

    If bSortedOnKeys Then Sort peFCT_SLISTS_SORTING_BYKEYS
    ExportValues = cavValues

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "gpcSortableList.ExportValues", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Exports keys
'-- Prerequisites : none
'-- Invoked       : gpcTable>Sort
'-- Args          : sort as boolean
'-- Returns       : 2D array of keys
'----------------------------------------------------------
Public Function ExportKeys(Optional ByVal bSortedOnKeys As Boolean = False) As Variant

    On Error GoTo ErrH:

    If bSortedOnKeys Then Sort peFCT_SLISTS_SORTING_BYKEYS
    ExportKeys = cavKeys

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "gpcSortableList.ExportKeys", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Public sort entry - refused on a table list : sorting one column alone
'                   would misalign the table. Use gpcTable.Sort, which sorts the first list
'                   then applies the same row order to every other one. Twin pattern of
'                   Clear / ClearInList
'-- Invoked       : public API
'----------------------------------------------------------
Public Function Sort( _
    Optional ByVal emxSORTMODE As peFCT_SLISTS_SORTING = peFCT_SLISTS_SORTING_BYKEYS, _
    Optional ByVal bResetIndexes As Boolean = False, _
    Optional ByVal iORDERINGMODE As Integer = 0)

    If cpBelongsToTable Then _
        Err.Raise vbObjectError + 1012, "gpcSortableList.Sort", _
            "List '" & cpListID & "' belongs to a table : sorting it alone would misalign the table. Use gpcTable.Sort."

    Sort = SortInList(emxSORTMODE, bResetIndexes, iORDERINGMODE)

End Function

'----------------------------------------------------------
'-- Purpose       : Sorts the list on behalf of the owning gpcTable - by keys, by values or back
'                   to the original order
'-- Prerequisites : none - a list of one row or less returns untouched
'-- Invoked       : Me>Sort ; gpcTable>Sort
'-- Args          : emxSORTMODE - what to sort on ; bResetIndexes - forget the original order ;
'                   iORDERINGMODE - 0 = compared as text, 1 = as numbers ; always ascending
'-- N.B           : the twin of Sort, reserved to the table : the three parallel arrays travel
'                   together, which is what keeps a table's lists aligned
'----------------------------------------------------------
Friend Function SortInList( _
    Optional ByVal emxSORTMODE As peFCT_SLISTS_SORTING = peFCT_SLISTS_SORTING_BYKEYS, _
    Optional ByVal bResetIndexes As Boolean = False, _
    Optional ByVal iORDERINGMODE As Integer = 0)

    On Error GoTo ErrH:

Dim avArr(1 To 3) As Variant

    If cpCount <= 1 Then Exit Function

    Select Case emxSORTMODE
        Case peFCT_SLISTS_SORTING_BYKEYS
            avArr(1) = cavKeys
            avArr(2) = cavValues
            avArr(3) = cavOriginalIndexes
        
        Case peFCT_SLISTS_SORTING_BYVALUES
            avArr(1) = cavValues
            avArr(2) = cavKeys
            avArr(3) = cavOriginalIndexes
        
        Case peFCT_SLISTS_SORTING_BYORIGINALORDER
            avArr(1) = cavOriginalIndexes
            avArr(2) = cavKeys
            avArr(3) = cavValues
    End Select

    QuickSort avArr, 1, cpCount, iORDERINGMODE

    Select Case emxSORTMODE
        Case peFCT_SLISTS_SORTING_BYKEYS
            cavKeys = avArr(1)
            cavValues = avArr(2)
            cavOriginalIndexes = avArr(3)

        Case peFCT_SLISTS_SORTING_BYVALUES
            cavValues = avArr(1)
            cavKeys = avArr(2)
            cavOriginalIndexes = avArr(3)

        Case peFCT_SLISTS_SORTING_BYORIGINALORDER
            cavOriginalIndexes = avArr(1)
            cavKeys = avArr(2)
            cavValues = avArr(3)
    End Select

    'TOIMPROVE(feat.) : check whether an asc/desc sortmode should be added
    cpSortMode = emxSORTMODE

    If bResetIndexes Then ResetIndexes

    SortInList = cavOriginalIndexes

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "gpcSortableList.SortInList", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Quick sort algorithm
'-- Prerequisites : none
'-- Invoked       : Me>Sort (recursive)
'-- Args          : array of arrays, lower value, higher value
'----------------------------------------------------------
Private Sub QuickSort( _
    ByRef avArr() As Variant, ByVal lFirst As Long, ByVal lLast As Long, _
    Optional ByVal sortMode As Long = 0)

    On Error GoTo ErrH:

Dim lLow As Long, lHigh As Long
Dim vMid As Variant
Dim vTmp(1 To 3) As Variant
Dim i As Long

    Do While lFirst < lLast

        lLow = lFirst
        lHigh = lLast

        If sortMode = 1 Then
            vMid = CDbl(avArr(1)((lFirst + lLast) \ 2, 1))
        Else
            vMid = CStr(avArr(1)((lFirst + lLast) \ 2, 1))
        End If

        Do While lLow <= lHigh
            If sortMode = 1 Then
                'numeric compare
                Do While CDbl(avArr(1)(lLow, 1)) < vMid: lLow = lLow + 1: Loop
                Do While CDbl(avArr(1)(lHigh, 1)) > vMid: lHigh = lHigh - 1: Loop
            Else
                'lexicographic compare
                Do While CStr(avArr(1)(lLow, 1)) < vMid: lLow = lLow + 1: Loop
                Do While CStr(avArr(1)(lHigh, 1)) > vMid: lHigh = lHigh - 1: Loop
            End If

            If lLow <= lHigh Then
                For i = 1 To 3
                    vTmp(i) = avArr(i)(lLow, 1)
                    avArr(i)(lLow, 1) = avArr(i)(lHigh, 1)
                    avArr(i)(lHigh, 1) = vTmp(i)
                Next i
                lLow = lLow + 1
                lHigh = lHigh - 1
            End If
        Loop

        '-- Recurses on the smaller partition and loops on the larger one : caps the stack
        '   depth at log2(n) whatever the data (recursing on both sides reaches O(n) in the
        '   degenerate cases -- 4 300 sectors were enough to overflow)
        If (lHigh - lFirst) < (lLast - lLow) Then
            If lFirst < lHigh Then QuickSort avArr, lFirst, lHigh, sortMode
            lFirst = lLow
        Else
            If lLow < lLast Then QuickSort avArr, lLow, lLast, sortMode
            lLast = lHigh
        End If

    Loop

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "gpcSortableList.QuickSort", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Faster ordering when list belongs to a table and has the same order as first column of table
'-- Prerequisites : none
'-- Invoked       : gpcTable>Sort
'-- Args          : array original indexes/new ordering indexes
'----------------------------------------------------------
Friend Sub ApplyRowOrder( _
    ByRef avNewOrder(), _
    ByVal emxSORTINGMODE As peFCT_SLISTS_SORTING)

    On Error GoTo ErrH:

Dim avNewKeys()      As Variant
Dim avNewValues()    As Variant
Dim avNewIndexes()   As Variant
Dim alPosByOrigIdx() As Long
Dim lSrc             As Long
Dim i                As Long

    ReDim avNewKeys(1 To cpCount, 1 To 1)
    ReDim avNewValues(1 To cpCount, 1 To 1)
    ReDim avNewIndexes(1 To cpCount, 1 To 1)

    ReDim alPosByOrigIdx(1 To cpCount)
    For i = 1 To cpCount
        alPosByOrigIdx(cavOriginalIndexes(i, 1)) = i
    Next i

    For i = 1 To cpCount
        lSrc = alPosByOrigIdx(avNewOrder(i, 1))
        avNewKeys(i, 1) = cavKeys(lSrc, 1)
        avNewValues(i, 1) = cavValues(lSrc, 1)
        avNewIndexes(i, 1) = cavOriginalIndexes(lSrc, 1)
    Next i

    cavKeys = avNewKeys
    cavValues = avNewValues
    cavOriginalIndexes = avNewIndexes

    cpSortMode = emxSORTINGMODE

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "gpcSortableList.ApplyRowOrder", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Resets indexes array
'-- Prerequisites : none
'-- Invoked       : Me>RemoveAtInList, Sort
'-- Args          : none
'----------------------------------------------------------
Friend Sub ResetIndexes()

    On Error GoTo ErrH:

Dim i As Long

    ReDim cavOriginalIndexes(LBound(cavKeys, 1) To UBound(cavKeys, 1), 1 To 1)   'same capacity as the keys
    For i = 1 To cpCount
        cavOriginalIndexes(i, 1) = i
    Next

    Exit Sub
    
ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "gpcSortableList.ResetIndexes", Err.Description, Erl


End Sub


'----------------------------------------------------------
' Events (Class)
'----------------------------------------------------------

'----------------------------------------------------------
'-- Purpose       : Initializes the list (count 0, no auto-sort, original-order mode).
'-- Prerequisites : none
'-- Invoked       : public API
'-- Args          : none
'----------------------------------------------------------
Private Sub Class_Initialize()
    #If mxDEBUG Then
    plGpcSortableListInstances = plGpcSortableListInstances + 1
    #End If
    cpCount = 0
    cpAutoSort = False
    cpSortMode = peFCT_SLISTS_SORTING_BYORIGINALORDER
End Sub

Private Sub Class_Terminate()
    #If mxDEBUG Then
    plGpcSortableListInstances = plGpcSortableListInstances - 1
    #End If
End Sub
