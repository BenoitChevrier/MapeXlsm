Attribute VB_Name = "xdevRubberduckTests"
'******************************************************************************
' MapeXlsm project - (c) B. Chevrier
' SPDX-License-Identifier: LicenseRef-MapeXlsm-1.0
' Licensed under the MapeXlsm License 1.0
' https://mapexlsm.fr/licence
' Third-party notices : see the NOTICE file
'******************************************************************************

'@TestModule
'@Folder("Tests")

Option Explicit
Option Private Module

#If mxDEBUG > 1 Then

#Const LateBind = LateBindTests

#If LateBind Then
    Private Assert As Object
    Private Fakes As Object
#Else
    Private Assert As Rubberduck.AssertClass
    Private Fakes As Rubberduck.FakesProvider
#End If

'----------------------------------------------------------
'-- Purpose       : Runs once per module : binds the Rubberduck Assert and Fakes objects, late-bound
'                   when LateBind is set
'-- Prerequisites : none
'-- Invoked       : -
'-- Args          : none
'----------------------------------------------------------
'@ModuleInitialize
Private Sub ModuleInitialize()
    'this method runs once per module.
    #If LateBind Then
        Set Assert = CreateObject("Rubberduck.AssertClass")
        Set Fakes = CreateObject("Rubberduck.FakesProvider")
    #Else
        Set Assert = New Rubberduck.AssertClass
        Set Fakes = New Rubberduck.FakesProvider
    #End If
End Sub


'@ModuleCleanup
Private Sub ModuleCleanup()
    'this method runs once per module.
    Set Assert = Nothing
    Set Fakes = Nothing
End Sub

'@TestInitialize
Private Sub TestInitialize()
    'This method runs before every test in the module..
End Sub

'@TestCleanup
Private Sub TestCleanup()
    'this method runs after every test in the module.
End Sub



'============================================================
' gpcSortableList
'============================================================

'@TestMethod("gpcSortableList")
' List loaded via FromSheet (base 1) -> RemoveAt of the
' last row -> Redim2DDim1(1 To 0) -> #9.
Private Sub RemoveAt_downToEmpty_doesNotThrow()
    On Error GoTo TestFail

    Dim avK() As Variant, avV() As Variant
    ReDim avK(1 To 2, 1 To 1): ReDim avV(1 To 2, 1 To 1)
    avK(1, 1) = "A": avK(2, 1) = "B"
    avV(1, 1) = 10:  avV(2, 1) = 20

    Dim sl As gpcSortableList
    Set sl = New gpcSortableList
    sl.LoadFromArrays avK, avV       ' arrays base 1, like FromSheet

    sl.Remove "A"
    sl.Remove "B"                    ' <- raised #9 before the Erase-on-empty fix

    Assert.AreEqual 0&, sl.Count, "Count must be 0 after removing every row"

TestExit:
    Exit Sub
TestFail:
    Assert.Fail "Raised #" & Err.Number & " : " & Err.Description
    Resume TestExit
End Sub


'============================================================
' gpcTable
'============================================================

'@TestMethod("gpcSortableList")
' Remove guard : Remove on a table list -> 1013, every list left untouched
Private Sub Remove_onTableList_raisesNamedError()
    Dim t As gpcTable, lErr As Long
    On Error GoTo TestFail

    Set t = BuildTable2x3()
    On Error Resume Next
    t.GetList("L1").Remove "K2"
    lErr = Err.Number
    On Error GoTo TestFail

    Assert.AreEqual vbObjectError + 1013, lErr, "Remove on a table list must be blocked"
    Assert.AreEqual 3&, CLng(t.GetList("L1").Count), "L1 must not have shrunk"
    Assert.AreEqual 3&, CLng(t.GetList("L2").Count), "L2 must not have shrunk"
    Assert.AreEqual 3&, CLng(t.RowsHeaders.Count), "the shared keys must not have shrunk"
    Exit Sub
TestFail:
    Assert.Fail "Raised #" & Err.Number & " : " & Err.Description
End Sub

'@TestMethod("gpcTable")
' RemoveRow takes the row out of every list and RowsHeaders ; the table stays sortable
Private Sub Sort_afterRemoveRow_doesNotThrow()
    Dim t As gpcTable
    On Error GoTo TestFail

    Set t = BuildTable2x3()
    t.RemoveRow "K2"

    Assert.AreEqual 2&, CLng(t.GetList("L1").Count), "L1 shrunk"
    Assert.AreEqual 2&, CLng(t.GetList("L2").Count), "L2 shrunk"
    Assert.AreEqual 2&, CLng(t.RowsHeaders.Count), "shared keys shrunk"

    t.Sort peFCT_SLISTS_SORTING_BYKEYS

    Assert.AreEqual 2&, CLng(t.RowsHeaders.Count), "the sort must keep the shared keys count"
    Assert.AreEqual "K1", CStr(t.GetList("L1").GetKey(1)), "first key after the sort"
    Assert.AreEqual "K3", CStr(t.GetList("L1").GetKey(2)), "second key after the sort"
    Exit Sub
TestFail:
    Assert.Fail "Raised #" & Err.Number & " : " & Err.Description
End Sub

'@TestMethod("gpcTable")
' Frozen contract : ToArray returns [column, row]. The 3 readers (LoadSettings-
' MapSettings, ufDataChoice.Activate, stub ufFormatting) read it backwards -> bugs.
Private Sub ToArray_returnsColumnRowShape()
    On Error GoTo TestFail

    Dim t As gpcTable, av As Variant
    Set t = New gpcTable
    t.AddNewList "L1"
    t("L1", "rowA") = "x"

    av = t.ToArray(True, True)      ' with column keys + row keys

    ' row key at dim1 = 1 ; first data row at dim2 = LBound+1
    Assert.AreEqual "rowA", CStr(av(1, LBound(av, 2) + 1)), _
                    "The row key must be at (1, firstRow)"

TestExit:
    Exit Sub
TestFail:
    Assert.Fail "Raised #" & Err.Number & " : " & Err.Description
    Resume TestExit
End Sub


'@TestMethod("gpcTable")
' Sheet round-trip : ToSheet then FromSheet must preserve the values
' (catches the transposition / save-load corruption class).
'@TestMethod("gpcTable")
' Sheet round-trip : ToSheet then FromSheet must preserve the values
' (catches the transposition / save-load corruption class).
' NB : >= 2 lists -- with a single list the header row shrinks to a
'      single cell and FromSheet raises #13 (row/column asymmetry bug).
' NB : throwaway temporary workbook, never ActiveSheet.
Private Sub RoundTrip_ToSheet_FromSheet_preservesValues()
    Dim wb As Workbook, ws As Worksheet
    On Error GoTo TestFail

    Application.EnableEvents = False          ' keeps the app's event handlers out
    Application.ScreenUpdating = False
    Set wb = Workbooks.Add
    Set ws = wb.Worksheets(1)

    Dim t As gpcTable, t2 As gpcTable
    Set t = New gpcTable
    t.AddNewList "Val"
    t.AddNewList "Val2"
    t("Val", "K1") = 42
    t("Val", "K2") = 7
    t("Val2", "K1") = 100
    t("Val2", "K2") = 200
    t.ToSheet ws.Range("A1"), True, True

    Set t2 = New gpcTable
    t2.FromSheet ws.Range("A1"), True, True, 3   ' 3 columns : row key + 2 lists

    Assert.AreEqual 42&, CLng(t2("Val", "K1")), "K1/Val round-trip"
    Assert.AreEqual 7&, CLng(t2("Val", "K2")), "K2/Val round-trip"
    Assert.AreEqual 100&, CLng(t2("Val2", "K1")), "K1/Val2 round-trip"
    Assert.AreEqual 200&, CLng(t2("Val2", "K2")), "K2/Val2 round-trip"

TestExit:
    On Error Resume Next
    If Not wb Is Nothing Then wb.Close SaveChanges:=False
    Application.ScreenUpdating = True
    Application.EnableEvents = True
    Exit Sub
TestFail:
    Assert.Fail "Raised #" & Err.Number & " : " & Err.Description
    Resume TestExit
End Sub

'@TestMethod("gpcTable")
' Edge case targeted by the FromSheet fix : a table with only one list => the
' column header row shrinks to a single cell. Range(1 cell).Value2
' returns a scalar assigned to a Variant() => #13 before the fix.
' Expected : red (#13) before the fix, green after.
Private Sub FromSheet_singleColumnKey_preservesValues()
    Dim wb As Workbook, ws As Worksheet
    On Error GoTo TestFail

    Application.EnableEvents = False          ' keeps the app's event handlers out
    Application.ScreenUpdating = False
    Set wb = Workbooks.Add
    Set ws = wb.Worksheets(1)

    Dim t As gpcTable, t2 As gpcTable
    Set t = New gpcTable
    t.AddNewList "Val"                        ' a single list : that is the whole point
    t("Val", "K1") = 42
    t("Val", "K2") = 7
    t.ToSheet ws.Range("A1"), True, True

    Set t2 = New gpcTable
    t2.FromSheet ws.Range("A1"), True, True, 2   ' 2 columns : row key + 1 list

    Assert.AreEqual 1&, CLng(t2.Count), "a single list must come back"
    Assert.AreEqual 42&, CLng(t2("Val", "K1")), "K1 round-trip"
    Assert.AreEqual 7&, CLng(t2("Val", "K2")), "K2 round-trip"

TestExit:
    On Error Resume Next
    If Not wb Is Nothing Then wb.Close SaveChanges:=False
    Application.ScreenUpdating = True
    Application.EnableEvents = True
    Exit Sub
TestFail:
    Assert.Fail "Raised #" & Err.Number & " : " & Err.Description
    Resume TestExit
End Sub


'----------------------------------------------------------
'-- Purpose       : Helper : a canonical valid geocoded source, shaped like Range.Value2 (1-based,
'                   headers in row 1)
'-- Prerequisites : none
'-- Invoked       : Me>GeocodedSource_latitudeOutOfRange_returnsFalse,
'                   >GeocodedSource_longitudeNotNumeric_returnsFalse,
'                   >GeocodedSource_missingId_returnsFalse, >GeocodedSource_valid_returnsTrue
'-- Args          : none
'-- Returns       : the array
'----------------------------------------------------------
Private Function BuildValidGeocodedArray() As Variant
    Dim av(1 To 3, 1 To 4) As Variant
    '-- Headers (row 1, not validated)
    av(1, 1) = "ID":   av(1, 2) = "Label": av(1, 3) = "Latitude": av(1, 4) = "Longitude"
    '-- Data rows
    av(2, 1) = "OBJ1": av(2, 2) = "Paris": av(2, 3) = 48.85:      av(2, 4) = 2.35
    av(3, 1) = "OBJ2": av(3, 2) = "Lyon":  av(3, 3) = 45.76:      av(3, 4) = 4.83
    BuildValidGeocodedArray = av
End Function

'@TestMethod("mxGeoCodedShapes")
' Compliant source -> True, empty message
Private Sub GeocodedSource_valid_returnsTrue()
    On Error GoTo TestFail

Dim gc As mxGeoCodedShapes
Dim av As Variant, sMsg As String

    Set gc = New mxGeoCodedShapes
    av = BuildValidGeocodedArray()

    Assert.IsTrue gc.IsValidGeocodedSourceArray(av, sMsg), "compliant source must be valid"
    Assert.AreEqual vbNullString, sMsg, "no message when valid"

    Exit Sub
TestFail:
    Assert.Fail "Raised #" & Err.Number & " : " & Err.Description
End Sub

'@TestMethod("mxGeoCodedShapes")
' Fewer than 4 columns -> False, key SOURCECOLUMNS
Private Sub GeocodedSource_tooFewColumns_returnsFalse()
    On Error GoTo TestFail

Dim gc As mxGeoCodedShapes
Dim av As Variant, sMsg As String

    Set gc = New mxGeoCodedShapes
    ReDim av(1 To 2, 1 To 3)
    av(1, 1) = "ID":   av(1, 2) = "Label": av(1, 3) = "Latitude"
    av(2, 1) = "OBJ1": av(2, 2) = "Paris": av(2, 3) = 48.85

    Assert.IsFalse gc.IsValidGeocodedSourceArray(av, sMsg), "3 columns must be invalid"
    Assert.AreEqual "MBX_USRWARNG_MSG_TEXT_SOURCECOLUMNS", sMsg, "columns key expected"

    Exit Sub
TestFail:
    Assert.Fail "Raised #" & Err.Number & " : " & Err.Description
End Sub

'@TestMethod("mxGeoCodedShapes")
' Headers without a data row -> False, key SOURCENODATA
Private Sub GeocodedSource_noDataRow_returnsFalse()
    On Error GoTo TestFail

Dim gc As mxGeoCodedShapes
Dim av As Variant, sMsg As String

    Set gc = New mxGeoCodedShapes
    ReDim av(1 To 1, 1 To 4)
    av(1, 1) = "ID": av(1, 2) = "Label": av(1, 3) = "Latitude": av(1, 4) = "Longitude"

    Assert.IsFalse gc.IsValidGeocodedSourceArray(av, sMsg), "headers alone must be invalid"
    Assert.AreEqual "MBX_USRWARNG_MSG_TEXT_SOURCENODATA", sMsg, "no-data key expected"

    Exit Sub
TestFail:
    Assert.Fail "Raised #" & Err.Number & " : " & Err.Description
End Sub

'@TestMethod("mxGeoCodedShapes")
' Empty identifier on a row -> False, key SOURCEMISSINGID
Private Sub GeocodedSource_missingId_returnsFalse()
    On Error GoTo TestFail

Dim gc As mxGeoCodedShapes
Dim av As Variant, sMsg As String

    Set gc = New mxGeoCodedShapes
    av = BuildValidGeocodedArray()
    av(2, 1) = ""                              ' empty ID

    Assert.IsFalse gc.IsValidGeocodedSourceArray(av, sMsg), "empty ID must be invalid"
    Assert.AreEqual "MBX_USRWARNG_MSG_TEXT_SOURCEMISSINGID", sMsg, "missing-id key expected"

    Exit Sub
TestFail:
    Assert.Fail "Raised #" & Err.Number & " : " & Err.Description
End Sub

'@TestMethod("mxGeoCodedShapes")
' Latitude outside [-90;90] -> False, key SOURCEBADLATITUDE
Private Sub GeocodedSource_latitudeOutOfRange_returnsFalse()
    On Error GoTo TestFail

Dim gc As mxGeoCodedShapes
Dim av As Variant, sMsg As String

    Set gc = New mxGeoCodedShapes
    av = BuildValidGeocodedArray()
    av(2, 3) = 200                             ' latitude out of bounds

    Assert.IsFalse gc.IsValidGeocodedSourceArray(av, sMsg), "latitude 200 must be invalid"
    Assert.AreEqual "MBX_USRWARNG_MSG_TEXT_SOURCEBADLATITUDE", sMsg, "bad-lat key expected"

    Exit Sub
TestFail:
    Assert.Fail "Raised #" & Err.Number & " : " & Err.Description
End Sub

'@TestMethod("mxGeoCodedShapes")
' Non-numeric longitude -> False, key SOURCEBADLONGITUDE
Private Sub GeocodedSource_longitudeNotNumeric_returnsFalse()
    On Error GoTo TestFail

Dim gc As mxGeoCodedShapes
Dim av As Variant, sMsg As String

    Set gc = New mxGeoCodedShapes
    av = BuildValidGeocodedArray()
    av(2, 4) = "east"                          ' non-numeric longitude

    Assert.IsFalse gc.IsValidGeocodedSourceArray(av, sMsg), "text longitude must be invalid"
    Assert.AreEqual "MBX_USRWARNG_MSG_TEXT_SOURCEBADLONGITUDE", sMsg, "bad-long key expected"

    Exit Sub
TestFail:
    Assert.Fail "Raised #" & Err.Number & " : " & Err.Description
End Sub

'@TestMethod("mxGeoCodedShapes")
' Not an array (scalar) -> False, key SOURCEEMPTY
Private Sub GeocodedSource_notAnArray_returnsFalse()
    On Error GoTo TestFail

Dim gc As mxGeoCodedShapes
Dim av As Variant, sMsg As String

    Set gc = New mxGeoCodedShapes
    av = "not an array"                        ' scalar

    Assert.IsFalse gc.IsValidGeocodedSourceArray(av, sMsg), "scalar must be invalid"
    Assert.AreEqual "MBX_USRWARNG_MSG_TEXT_SOURCEEMPTY", sMsg, "source-empty key expected"

    Exit Sub
TestFail:
    Assert.Fail "Raised #" & Err.Number & " : " & Err.Description
End Sub


'=====================================================================
' Locking in the gpcTable / gpcSortableList behaviour
'=====================================================================

'----------------------------------------------------------
'-- Purpose       : Helper : a canonical aligned table of 2 lists x 3 rows
'-- Prerequisites : none
'-- Invoked       : Me (10 procedures)
'-- Args          : none
'-- Returns       : the table
'----------------------------------------------------------
Private Function BuildTable2x3() As gpcTable
    Dim t As gpcTable
    Set t = New gpcTable
    t.AddNewList "L1"
    t.AddNewList "L2"
    t.AddToList "L1", "K1", 10: t.AddToList "L1", "K2", 20: t.AddToList "L1", "K3", 30
    t.AddToList "L2", "K1", 100: t.AddToList "L2", "K2", 200: t.AddToList "L2", "K3", 300
    Set BuildTable2x3 = t
End Function

'@TestMethod("gpcTable")
' Alignment guard (4.1) : misaligned table -> named error 1004, not a cryptic #9
Private Sub Sort_misalignedTable_raisesNamedError()
    Dim t As gpcTable, lErr As Long
    On Error GoTo TestFail

    Set t = New gpcTable
    t.AddNewList "L1"
    t.AddNewList "L2"
    t.AddToList "L1", "K1", 1
    t.AddToList "L1", "K2", 2          ' L2 left empty -> misalignment

    On Error Resume Next
    t.Sort
    lErr = Err.Number
    On Error GoTo TestFail

    Assert.AreEqual vbObjectError + 1004, lErr, "Sort must raise the named alignment error"
    Exit Sub
TestFail:
    Assert.Fail "Raised #" & Err.Number & " : " & Err.Description
End Sub

'@TestMethod("gpcSortableList")
' Clear guard (4.3) : Clear on a table list -> 1011
Private Sub Clear_onTableList_raisesNamedError()
    Dim t As gpcTable, lErr As Long
    On Error GoTo TestFail

    Set t = BuildTable2x3()
    On Error Resume Next
    t.GetList("L1").Clear
    lErr = Err.Number
    On Error GoTo TestFail

    Assert.AreEqual vbObjectError + 1011, lErr, "Clear on a table list must be blocked"
    Assert.AreEqual 3&, CLng(t.GetList("L1").Count), "the list must not have been emptied"
    Exit Sub
TestFail:
    Assert.Fail "Raised #" & Err.Number & " : " & Err.Description
End Sub

'@TestMethod("gpcSortableList")
' AutoSort guard (4.4) : AutoSort=True on a table list -> 1010
Private Sub AutoSort_onTableList_raisesNamedError()
    Dim t As gpcTable, lErr As Long
    On Error GoTo TestFail

    Set t = BuildTable2x3()
    On Error Resume Next
    t.GetList("L1").AutoSort = True
    lErr = Err.Number
    On Error GoTo TestFail

    Assert.AreEqual vbObjectError + 1010, lErr, "AutoSort on a table list must be blocked"
    Exit Sub
TestFail:
    Assert.Fail "Raised #" & Err.Number & " : " & Err.Description
End Sub

'@TestMethod("gpcTable")
' ClearRows : empties the rows, keeps the columns, refillable
Private Sub ClearRows_keepsColumnsDropsRows()
    Dim t As gpcTable
    On Error GoTo TestFail

    Set t = BuildTable2x3()
    t.ClearRows

    Assert.AreEqual 2&, CLng(t.Count), "the columns must survive"
    Assert.AreEqual 0&, CLng(t.RowsHeaders.Count), "the row keys must be emptied"
    Assert.AreEqual 0&, CLng(t.GetList("L1").Count), "the lists must be empty"

    t.AddToList "L1", "N1", 1
    t.AddToList "L2", "N1", 2
    Assert.AreEqual 1&, CLng(t.RowsHeaders.Count), "the table must stay refillable"
    Exit Sub
TestFail:
    Assert.Fail "Raised #" & Err.Number & " : " & Err.Description
End Sub

'@TestMethod("gpcTable")
' Sorting a 1-row table = no-op without error
Private Sub Sort_oneRowTable_noOp()
    Dim t As gpcTable, lErr As Long
    On Error GoTo TestFail

    Set t = New gpcTable
    t.AddNewList "L1": t.AddNewList "L2"
    t.AddToList "L1", "K1", 1
    t.AddToList "L2", "K1", 2

    On Error Resume Next
    t.Sort
    lErr = Err.Number
    On Error GoTo TestFail

    Assert.AreEqual 0&, lErr, "sorting a 1-row table must not raise"
    Assert.AreEqual 1&, CLng(t.GetList("L1").Count), "content intact"
    Exit Sub
TestFail:
    Assert.Fail "Raised #" & Err.Number & " : " & Err.Description
End Sub

'@TestMethod("gpcSortableList")
' Deserializing "Null"/"Empty" (Set Item = Null would raise #424)
Private Sub ItemGet_deserializesNullAndEmpty()
    Dim lst As gpcSortableList
    On Error GoTo TestFail

    Set lst = New gpcSortableList
    lst.Add "K1", "Null"
    lst.Add "K2", "Empty"

    Assert.IsTrue IsNull(lst.Item("K1")), "'Null' must turn back into Null"
    Assert.IsTrue IsEmpty(lst.Item("K2")), "'Empty' must turn back into Empty"
    Exit Sub
TestFail:
    Assert.Fail "Raised #" & Err.Number & " : " & Err.Description
End Sub

'@TestMethod("gpcTable")
' RemoveRow : removes the row from every list + RowsHeaders, table sortable afterwards
Private Sub RemoveRow_removesFromAllListsAndKeys()
    Dim t As gpcTable
    On Error GoTo TestFail

    Set t = BuildTable2x3()
    t.RemoveRow "K2"

    Assert.AreEqual 2&, CLng(t.RowsHeaders.Count), "shared key removed"
    Assert.AreEqual 2&, CLng(t.GetList("L1").Count), "L1 shrunk"
    Assert.AreEqual 2&, CLng(t.GetList("L2").Count), "L2 shrunk"
    Assert.IsFalse t.GetList("L1").ContainsKey("K2"), "K2 absent from L1"

    t.Sort   ' alignment must hold -> no #9
    Assert.AreEqual "K1", CStr(t.GetList("L1").GetKey(1))
    Exit Sub
TestFail:
    Assert.Fail "Raised #" & Err.Number & " : " & Err.Description
End Sub

'@TestMethod("gpcTable")
' ToArray single-list -> shape [2, n+1] and correct values
Private Sub ToArray_singleList_shapeAndValues()
    Dim t As gpcTable
    Dim av() As Variant
    On Error GoTo TestFail

    Set t = BuildTable2x3()
    av = t.ToArray(True, True, "L2")

    Assert.AreEqual 2&, CLng(UBound(av, 1)), "dim1 = row keys + 1 list"
    Assert.AreEqual 4&, CLng(UBound(av, 2)), "dim2 = 3 rows + header"
    Assert.AreEqual "L2", CStr(av(2, 1)), "column header"
    Assert.AreEqual "K1", CStr(av(1, 2)), "row 1 key"
    Assert.AreEqual 100&, CLng(av(2, 2)), "row 1 value"
    Assert.AreEqual 300&, CLng(av(2, 4)), "row 3 value"
    Exit Sub
TestFail:
    Assert.Fail "Raised #" & Err.Number & " : " & Err.Description
End Sub

'@TestMethod("gpcSortableList")
' Clone after a sort -> order and mode inherited
Private Sub Clone_afterSort_keepsOrderAndMode()
    Dim lst As gpcSortableList, cl As gpcSortableList
    On Error GoTo TestFail

    Set lst = New gpcSortableList
    lst.Add "B", 2
    lst.Add "A", 1
    lst.Sort peFCT_SLISTS_SORTING_BYKEYS

    Set cl = lst.Clone("c2")

    Assert.AreEqual CLng(peFCT_SLISTS_SORTING_BYKEYS), CLng(cl.sortMode), "sort mode inherited"
    Assert.AreEqual "A", CStr(cl.GetKey(1)), "sorted order kept"
    Assert.AreEqual 2&, CLng(cl.Item("B")), "values kept"
    Exit Sub
TestFail:
    Assert.Fail "Raised #" & Err.Number & " : " & Err.Description
End Sub

'@TestMethod("gpcSortableList")
' Bonus 3.7 : Clone with the same ID on a table list -> -23457789 (before the fix : #13 because Source=Me)
Private Sub Clone_sameIdOnTableList_raisesNamedError()
    Dim t As gpcTable, lErr As Long
    On Error GoTo TestFail

    Set t = BuildTable2x3()
    On Error Resume Next
    t.GetList("L1").Clone "L1"
    lErr = Err.Number
    On Error GoTo TestFail

    Assert.AreEqual -23457789, lErr, "the named raise must come out, not a #13"
    Exit Sub
TestFail:
    Assert.Fail "Raised #" & Err.Number & " : " & Err.Description
End Sub

'@TestMethod("gpcTable")
' RemoveList purges the registry -> no false ghost 'same mode'
Private Sub RemoveList_thenSortToArray_noGhostModeError()
    Dim t As gpcTable, lErr As Long
    Dim av() As Variant
    On Error GoTo TestFail

    Set t = BuildTable2x3()
    t.RemoveList "L2"
    t.Sort                              ' L1 -> BYKEYS ; ghost L2 = BYORIGINALORDER before the fix

    On Error Resume Next
    av = t.ToArray(True, True)
    lErr = Err.Number
    On Error GoTo TestFail

    Assert.AreEqual 0&, lErr, "no false 'same mode' caused by the ghost entry"
    Assert.AreEqual 2&, CLng(UBound(av, 1)), "1 remaining list + keys"
    Exit Sub
TestFail:
    Assert.Fail "Raised #" & Err.Number & " : " & Err.Description
End Sub

'@TestMethod("gpcTable")
' Clear fix : the sort-mode registry is reset along with the table
Private Sub Clear_resetsSortRegistry()
    Dim t As gpcTable, lErr As Long
    Dim av() As Variant
    On Error GoTo TestFail

    Set t = BuildTable2x3()
    t.Sort                              ' registry : L1, L2 = BYKEYS
    t.Clear
    t.AddNewList "L3"
    t.AddToList "L3", "K1", 1           ' L3 = BYORIGINALORDER

    On Error Resume Next
    av = t.ToArray(True, True)
    lErr = Err.Number
    On Error GoTo TestFail

    Assert.AreEqual 0&, lErr, "no L1/L2 ghosts after Clear"
    Exit Sub
TestFail:
    Assert.Fail "Raised #" & Err.Number & " : " & Err.Description
End Sub


'@TestMethod("gpcTable")
Private Sub Clone_isIndependentDeepCopy()
    On Error GoTo TestFail

    Dim t As gpcTable, c As gpcTable
    Set t = New gpcTable
    t.AddNewList "L1": t.AddNewList "L2"
    t("L1", "K1") = 10:  t("L2", "K1") = 100
    t("L1", "K2") = 20:  t("L2", "K2") = 200

    Set c = t.Clone

    '-- same content
    Assert.AreEqual 2&, CLng(c.Count), "clone has both lists"
    Assert.AreEqual 10&, CLng(c("L1", "K1")), "value copied"
    Assert.AreEqual 200&, CLng(c("L2", "K2")), "value copied"

    '-- mutating the source must not touch the clone
    t("L1", "K1") = 999
    Assert.AreEqual 10&, CLng(c("L1", "K1")), "clone independent from source mutation"

    '-- adding a key to the source must not reach the clone
    t("L1", "K3") = 30
    Assert.AreEqual 2&, CLng(c.GetList("L1").Count), "clone not affected by new source key"

    Exit Sub
TestFail:
    Assert.Fail "Raised #" & Err.Number & " : " & Err.Description
End Sub

'@TestMethod("mxGeoCodedShapes")
' As many data rows as the geocoded serial allows -> True, empty message
Private Sub GeocodedSource_rowCeiling_returnsTrue()
    On Error GoTo TestFail

Dim gc As mxGeoCodedShapes
Dim av As Variant, sMsg As String

    Set gc = New mxGeoCodedShapes
    av = BuildGeocodedArrayOfRows(9999)

    Assert.IsTrue gc.IsValidGeocodedSourceArray(av, sMsg), "the ceiling itself must be valid"
    Assert.AreEqual vbNullString, sMsg, "no message when valid"

    Exit Sub
TestFail:
    Assert.Fail "Raised #" & Err.Number & " : " & Err.Description
End Sub

'@TestMethod("mxGeoCodedShapes")
' One data row over the ceiling -> False, key SOURCETOOMANYROWS
Private Sub GeocodedSource_tooManyRows_returnsFalse()
    On Error GoTo TestFail

Dim gc As mxGeoCodedShapes
Dim av As Variant, sMsg As String

    Set gc = New mxGeoCodedShapes
    av = BuildGeocodedArrayOfRows(9999 + 1)

    Assert.IsFalse gc.IsValidGeocodedSourceArray(av, sMsg), "one row over the ceiling must be invalid"
    Assert.AreEqual "MBX_USRWARNG_MSG_TEXT_SOURCETOOMANYROWS", sMsg, "too-many-rows key expected"

    Exit Sub
TestFail:
    Assert.Fail "Raised #" & Err.Number & " : " & Err.Description
End Sub

'----------------------------------------------------------
'-- Purpose       : Helper : a valid geocoded source of a given number of data rows, shaped like
'                   Range.Value2 (1-based, headers in row 1)
'-- Prerequisites : none
'-- Invoked       : Me>GeocodedSource_rowCeiling_returnsTrue, >GeocodedSource_tooManyRows_returnsFalse
'-- Args          : lRowsCount - the number of data rows
'-- Returns       : the array
'----------------------------------------------------------
Private Function BuildGeocodedArrayOfRows(ByVal lRowsCount As Long) As Variant

Dim av() As Variant
Dim i    As Long

    ReDim av(1 To lRowsCount + 1, 1 To 4)
    av(1, 1) = "ID"
    av(1, 2) = "Label"
    av(1, 3) = "Latitude"
    av(1, 4) = "Longitude"
    For i = 2 To lRowsCount + 1
        av(i, 1) = "OBJ" & i
        av(i, 2) = "Point " & i
        av(i, 3) = 45
        av(i, 4) = 5
    Next i
    BuildGeocodedArrayOfRows = av

End Function

#End If

