Attribute VB_Name = "fmodArraysFunctions"
'******************************************************************************
' MapeXlsm project - (c) B. Chevrier
' SPDX-License-Identifier: LicenseRef-MapeXlsm-1.0
' Licensed under the MapeXlsm License 1.0
' https://mapexlsm.fr/licence
' Third-party notices : see the NOTICE file
'******************************************************************************

'------------------------------------------------------------------------------
'
' Module name   :   fmodArraysFunctions
' Purpose       :   arrays helpers
' Depends on    :   gpcDictionary
'
'------------------------------------------------------------------------------


'--------------------------------------
' Methods
'--------------------------------------
' Public  DeleteDuplicates1Col      (ByRef avToProcess()) As Variant            : Deletes duplicates in an array (1D)
' Public  DeleteDuplicatesNCol      (ByRef avToProcess()) As Variant            : Deletes duplicates in an array (2D)
' Public  DeleteDuplicateRowsByKeyCol _
'                                   (ByRef avToProcess As Variant, _
'                                    ByVal lKeyColumn As Long) As Variant       : drops the rows whose KEY column value has already been seen, keeping the first occurrence
' Public  DeleteEmptyRows           (ByRef avToProcess As Variant, _
'                                    Optional ByVal iCol As Variant) As Variant : Deletes rows of the array passed in argument for the empty column iCol
' Public  Diff                      (ByRef avToProcess1(), ByRef avToProcess2()) _
'                                                                     As Variant: Gives the difference between two arrays
' Public  FirstEmptyColumn          (ByRef avToProcess() As Variant, _
'                                      ByVal lRow As Long) As Long              : Determines the first empty column in a 2D array for a specified row
' Public  Intersect                 (ByRef avToProcess1() As Variant, _
'                                      ByRef avToProcess2() As Variant) _
'                                                                    As Variant : Gives the intersection between two arrays
' Public  IsArrayEmpty              (ByRef avToProcess As Variant) As Boolean   : Determines if an array is empty
' Public  Redim2DDim1               (ByRef avToProcess() As Variant, _
'                                    ByVal lSuppRowsCount As Long)              : Redimensions the first dimension of a 2D array
' Public  Sort                      (ByRef avToProcess(), _
'                                    ByVal lLeftLimit As Long, _
'                                    ByVal lRightLimit As Long)  As Variant     : Sorts a 1D array
' Public  SortWithColChoice         (ByRef avToProcess, _
'                                    ByVal lMin As Long, ByVal lMax As Long, _
'                                    ByVal iSortedColumn As Long)               : Sorts a 2D array based on a specified column
' Public  SortVectorAscending       (ByRef avValues As Variant)                 : sorts a small 1-D array of values ascending, in place
'
' Public  DeleteRowWithColumnAndKey (ByRef avToProcess(), ByVal lColumn As Long, _
'                                    ByVal vKey As Variant) As Variant          : Deletes a row from a 2D array based on a column value
' Public TransposeArray             (ByRef avToTranspose As Variant) As Variant : Transposes a 2D array
' Public GetColumnAsFlatArray       (ByRef avToFlatten As Variant) As Variant   : Transposes 1-column 2D array to a 1D array
' Private AddFold                   (ByVal lFirst As Long, _
'                                    ByVal lLast As Long, _
'                                    ByVal sTo As String)                       : appends a range of character codes to the folding table, all mapped to the same replacement
' Private InitFoldingTable          ()                                          : builds the accent-folding table, once per session
' Public  CollationKey              (ByVal sText As String) As String           : the sort key of a label
' Public  SortedRowsByTextColumn    (ByVal avRows As Variant, _
'                                    ByVal lTextColumn As Long) As Variant      : returns the rows of a 2-D array ordered alphabetically on one text column, accents folded
'--------------------------------------


Option Explicit

Private msFoldFrom                      As String
Private msFoldTo                        As String


'----------------------------------------------------------
'-- Purpose       : Deletes duplicates in an array (1D)
'-- Prerequisites : None
'-- Invoked       : public API
'-- Args          : Array to process
'-- Returns       : Array without duplicates
'----------------------------------------------------------
Public Function DeleteDuplicates1Col(ByRef avToProcess()) As Variant

    On Error GoTo ErrH:

Dim oDictnry    As Object
Dim avTmp()
Dim vItm        As Variant
Dim sKey        As String
Dim i           As Long
    
    Set oDictnry = New gpcDictionary
    For i = LBound(avToProcess) To UBound(avToProcess)
        sKey = avToProcess(i)
        oDictnry(sKey) = vbNullString
    Next i
    If oDictnry.Count > 0 Then
        ReDim avTmp(0 To oDictnry.Count - 1)
        i = 0
        For Each vItm In oDictnry.Keys
            If vItm <> vbNullString Then
                avTmp(i) = vItm
                i = i + 1
            End If
        Next
        If i > 0 Then ReDim Preserve avTmp(0 To i - 1) Else Erase avTmp
    End If

    DeleteDuplicates1Col = avTmp

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "fmodArraysFunctions.DeleteDuplicates1Col", Err.Description, Erl

End Function


'----------------------------------------------------------
'-- Purpose       : Deletes duplicates in an array (2D)
'-- Prerequisites : None
'-- Invoked       : public API
'-- Args          : Array to process
'-- Returns       : Array without duplicates
'----------------------------------------------------------
Public Function DeleteDuplicatesNCol(ByRef avToProcess()) As Variant
  
    On Error GoTo ErrH:
  
Dim oDictnry    As Object
Dim avTmp()
Dim sKey        As String
Dim iRow        As Long
Dim i           As Long, j As Long

    Set oDictnry = New gpcDictionary

    For i = LBound(avToProcess, 1) To UBound(avToProcess, 1)
        sKey = vbNullString
        For j = LBound(avToProcess, 2) To UBound(avToProcess, 2)
            sKey = sKey & avToProcess(i, j)
        Next j
        If Not oDictnry.Exists(sKey) Then oDictnry.Add sKey, True
    Next i

    ReDim avTmp(LBound(avToProcess, 1) To LBound(avToProcess, 1) + oDictnry.Count - 1, _
                LBound(avToProcess, 2) To UBound(avToProcess, 2))

    oDictnry.RemoveAll
    iRow = LBound(avToProcess, 1) - 1
    For i = LBound(avToProcess, 1) To UBound(avToProcess, 1)
        sKey = vbNullString
        For j = LBound(avToProcess, 2) To UBound(avToProcess, 2)
            sKey = sKey & avToProcess(i, j)
        Next j
        If Not oDictnry.Exists(sKey) Then
            oDictnry.Add sKey, True
            iRow = iRow + 1
            For j = LBound(avToProcess, 2) To UBound(avToProcess, 2)
                avTmp(iRow, j) = avToProcess(i, j)
            Next j
        End If
    Next i

    DeleteDuplicatesNCol = avTmp
    
    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "fmodArraysFunctions.DeleteDuplicatesNCol", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Drops the rows whose KEY column value has already been seen, keeping the
'                   first occurrence and the original row order
'-- Prerequisites : avToProcess is a 2-D array
'-- Invoked       : public API
'-- Args          : avToProcess - the 2-D array to filter
'                   lKeyColumn  - the column duplicates are judged on
'-- Returns       : a 2-D array, same bounds on dimension 2, fewer rows on dimension 1
'-- N.B           : two passes and no Application.Transpose, unlike DeleteDuplicatesNCol which
'                   concatenates every column into a key and transposes twice. That cost over
'                   a second on a 35 000-row source - and Transpose caps at 65 536 rows, a
'                   ceiling this family of sources is heading for
'----------------------------------------------------------
Public Function DeleteDuplicateRowsByKeyCol(ByRef avToProcess As Variant, ByVal lKeyColumn As Long) As Variant

    On Error GoTo ErrH:

Dim oSeen   As gpcDictionary
Dim avOut() As Variant
Dim sKey    As String
Dim lRow    As Long, lCol As Long, lKept As Long

'---- Pass 1 : how many rows survive
    Set oSeen = New gpcDictionary
    For lRow = LBound(avToProcess, 1) To UBound(avToProcess, 1)
        sKey = CStr(avToProcess(lRow, lKeyColumn))
        If Not oSeen.Exists(sKey) Then
            oSeen.Add sKey, True
            lKept = lKept + 1
        End If
    Next lRow

    ReDim avOut(LBound(avToProcess, 1) To LBound(avToProcess, 1) + lKept - 1, _
                LBound(avToProcess, 2) To UBound(avToProcess, 2))

'---- Pass 2 : copy the first occurrence of each key
    oSeen.RemoveAll
    lKept = LBound(avToProcess, 1) - 1
    For lRow = LBound(avToProcess, 1) To UBound(avToProcess, 1)
        sKey = CStr(avToProcess(lRow, lKeyColumn))
        If Not oSeen.Exists(sKey) Then
            oSeen.Add sKey, True
            lKept = lKept + 1
            For lCol = LBound(avToProcess, 2) To UBound(avToProcess, 2)
                avOut(lKept, lCol) = avToProcess(lRow, lCol)
            Next lCol
        End If
    Next lRow

    DeleteDuplicateRowsByKeyCol = avOut

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "fmodArraysFunctions.DeleteDuplicateRowsByKeyCol", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Deletes the rows of an array whose column iCol is empty (works for 1D
'                   and 2D arrays).
'-- Prerequisites : None
'-- Invoked       : public API
'-- Args          : avToProcess - the array (1D or 2D)
'                   iCol        - optional column to test (2D)
'-- Returns       : the array without its empty rows
'----------------------------------------------------------
Public Function DeleteEmptyRows(ByRef avToProcess As Variant, Optional ByVal iCol As Variant) As Variant
       
    On Error GoTo ErrH:
    
Dim avTmp()
Dim bIs2DArr As Boolean
Dim n        As Long
Dim i        As Long, j As Long, k As Long
        
    If Not IsArrayEmpty(avToProcess) Then
        
        On Error Resume Next
        i = UBound(avToProcess, 2)
        If Err.Number <> 0 Then bIs2DArr = False Else bIs2DArr = True
        On Error GoTo ErrH:
        
        
        If bIs2DArr Then
            
            If IsMissing(iCol) Then iCol = LBound(avToProcess, 2)
            
            '2D array
            For i = LBound(avToProcess, 1) To UBound(avToProcess, 1)
                If avToProcess(i, iCol) <> vbNullString Then n = n + 1
            Next i
            
            ReDim avTmp(LBound(avToProcess, 1) To n - 1 + LBound(avToProcess, 1), LBound(avToProcess, 2) To UBound(avToProcess, 2))
            j = LBound(avToProcess, 1)
            For i = LBound(avToProcess, 1) To UBound(avToProcess)
                If avToProcess(i, iCol) <> vbNullString Then
                    For k = LBound(avToProcess, 2) To UBound(avToProcess, 2)
                        avTmp(j, k) = avToProcess(i, k)
                    Next k
                    j = j + 1
                End If
            Next i
        
        Else
            
            '1D array
            For i = LBound(avToProcess) To UBound(avToProcess)
                If avToProcess(i) <> vbNullString Then n = n + 1
            Next i
            
            ReDim avTmp(LBound(avToProcess) To n - 1)
            For i = LBound(avToProcess) To UBound(avToProcess)
                If avToProcess(i) <> vbNullString Then
                    avTmp(j) = avToProcess(i)
                    j = j + 1
                End If
            Next i
        
        End If
        
    End If
    
    DeleteEmptyRows = avTmp

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "fmodArraysFunctions.DeleteEmptyRows", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Gives the difference between two arrays (items of the 1st absent from the 2nd).
'-- Prerequisites : None
'-- Invoked       : public API
'-- Args          : avToProcess1 - the first array
'                   avToProcess2 - the second array
'-- Returns       : the difference array
'----------------------------------------------------------
Public Function Diff(ByRef avToProcess1(), ByRef avToProcess2()) As Variant
    
    On Error GoTo ErrH:
    
Dim oDictnry1   As Object
Dim oDictnry2   As Object
Dim avDiff()
Dim vTmp        As Variant
Dim i           As Long
Dim v           As Variant

    Set oDictnry1 = New gpcDictionary
    Set oDictnry2 = New gpcDictionary
    
    For Each v In avToProcess2
        vTmp = v
        oDictnry1(vTmp) = vbNullString
    Next
    
    For Each v In avToProcess1
        vTmp = v
        If Not oDictnry1.Exists(vTmp) Then oDictnry2(vTmp) = vbNullString
    Next
    
    ReDim avDiff(0 To oDictnry2.Count)
    
    For Each v In oDictnry2.Keys
        avDiff(i) = v
        i = i + 1
    Next
    
    If oDictnry2.Count > 0 Then
        Diff = avDiff
    End If
   
    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "fmodArraysFunctions.Diff", Err.Description, Erl

End Function


'----------------------------------------------------------
'-- Purpose       : Determines the first empty column of a 2D array for a given row.
'-- Prerequisites : None
'-- Invoked       : public API
'-- Args          : avToProcess - the 2D array
'                   lRow        - the row to scan
'-- Returns       : the first empty column index (Long)
'----------------------------------------------------------
Public Function FirstEmptyColumn(ByRef avToProcess() As Variant, ByVal lRow As Long) As Long
    
    On Error GoTo ErrH:
    
Dim i As Long

    i = LBound(avToProcess, 2)
    Do While avToProcess(lRow, i) <> vbNullString
        i = i + 1
        If i > UBound(avToProcess, 2) Then Exit Do
    Loop
    FirstEmptyColumn = i

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "fmodArraysFunctions.FirstEmptyColumn", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Gives the intersection between two arrays.
'-- Prerequisites : None
'-- Invoked       : public API
'-- Args          : avToProcess1 - the first array
'                   avToProcess2 - the second array
'-- Returns       : the intersection array
'----------------------------------------------------------
Public Function Intersect(ByRef avToProcess1() As Variant, ByRef avToProcess2() As Variant) As Variant
    
    On Error GoTo ErrH:
    
Dim oDictnry1   As Object
Dim oDictnry2   As Object
Dim avTmp()
Dim vTmp        As Variant
Dim v           As Variant
Dim i           As Long
 
    Set oDictnry1 = New gpcDictionary
    Set oDictnry2 = New gpcDictionary
    
    For Each v In avToProcess1
        vTmp = v
        If Not oDictnry1.Exists(vTmp) Then oDictnry1(vTmp) = vbNullString
    Next
    
    For Each v In avToProcess2
        vTmp = v
        If v <> vbNullString And oDictnry1.Exists(vTmp) Then
            If Not oDictnry2.Exists(vTmp) Then oDictnry2(vTmp) = vbNullString
        End If
    Next
    
    On Error Resume Next
    vTmp = Application.Caller.Rows.Count
    If Err = 0 Then ReDim avTmp(1 To vTmp) Else ReDim avTmp(1 To oDictnry2.Count)
    On Error GoTo ErrH:
    
    i = 1
    For Each v In oDictnry2.Keys
        avTmp(i) = v
        i = i + 1
    Next
    
    Intersect = avTmp

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "fmodArraysFunctions.Intersect", Err.Description, Erl

End Function


'----------------------------------------------------------
'-- Purpose       : Determines whether an array is empty (unallocated).
'-- Prerequisites : None
'-- Invoked       : Me>DeleteEmptyRows ; gpcSortableList>Count, >IndexOfKey, >IndexOfValue,
'                   >RebuildKeyIndex, >RemoveAtInList ; public API
'-- Args          : avToProcess - the array to test
'-- Returns       : True if the array is empty
'----------------------------------------------------------
Public Function IsArrayEmpty(ByRef avToProcess As Variant) As Boolean
    
Dim i As Long

    On Error GoTo ErrH:
    
    IsArrayEmpty = False
    i = UBound(avToProcess, 1)
    
    Exit Function
    
ErrH:
    If Err.Number <> 0 Then IsArrayEmpty = True
    
End Function


'----------------------------------------------------------
'-- Purpose       : Redimensions the first dimension of a 2D array by adding (or removing,
'                   if negative) lSuppRowsCount rows.
'-- Prerequisites : None
'-- Invoked       : gpcSortableList>AddInList ; public API
'-- Args          : avToProcess    - the 2D array (modified in place)
'                   lSuppRowsCount - rows to add (negative to remove)
'----------------------------------------------------------
Public Sub Redim2DDim1( _
    ByRef avToProcess() As Variant, _
    ByVal lSuppRowsCount As Long)

    On Error GoTo ErrH:

Dim avTmp      As Variant
Dim lMaxD1      As Long
Dim lMaxD2      As Long
Dim lMinD1      As Long
Dim lMinD2      As Long
Dim i           As Long
Dim j           As Long

    lMinD1 = LBound(avToProcess, 1)
    lMaxD1 = UBound(avToProcess, 1)
    lMinD2 = LBound(avToProcess, 2)
    lMaxD2 = UBound(avToProcess, 2)
    
    avTmp = avToProcess
    ReDim avToProcess(lMinD1 To lMaxD1 + lSuppRowsCount, lMinD2 To lMaxD2)
    
    For i = LBound(avTmp) To UBound(avTmp) + IIf(lSuppRowsCount < 0, lSuppRowsCount, 0)
        For j = lMinD2 To lMaxD2
            If TypeOf avTmp(i, j) Is Object  Then
                Set avToProcess(i, j) = avTmp(i, j)
            Else
                avToProcess(i, j) = avTmp(i, j)
            End If
        Next j
    Next i
    
    Exit Sub
    
ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "fmodArraysFunctions.Redim2DDim1", Err.Description, Erl

End Sub


'----------------------------------------------------------
'-- Purpose       : Sorts a 1D array in place (quicksort) between two bounds.
'-- Prerequisites : None
'-- Invoked       : public API
'-- Args          : avToProcess - the 1D array (sorted in place)
'                   lLeftLimit  - the left bound
'                   lRightLimit - the right bound
'-- Returns       : the sorted array
'----------------------------------------------------------
Public Function Sort(ByRef avToProcess(), ByVal lLeftLimit As Long, ByVal lRightLimit As Long) As Variant
    
    On Error GoTo ErrH:
    
Dim lTmpLeft    As Long
Dim lTmpRight   As Long
Dim vRef        As Variant
Dim vTmp        As Variant
 
    vRef = avToProcess((lLeftLimit + lRightLimit) \ 2)
    lTmpLeft = lLeftLimit
    lTmpRight = lRightLimit
    Do
        Do While avToProcess(lTmpLeft) < vRef: lTmpLeft = lTmpLeft + 1: Loop
        Do While vRef < avToProcess(lTmpRight): lTmpRight = lTmpRight - 1: Loop
        If lTmpLeft <= lTmpRight Then
            vTmp = avToProcess(lTmpLeft)
            avToProcess(lTmpLeft) = avToProcess(lTmpRight)
            avToProcess(lTmpRight) = vTmp
            lTmpLeft = lTmpLeft + 1
            lTmpRight = lTmpRight - 1
        End If
    Loop While lTmpLeft <= lTmpRight
    If lTmpLeft < lRightLimit Then Call Sort(avToProcess, lTmpLeft, lRightLimit)
    If lLeftLimit < lTmpRight Then Call Sort(avToProcess, lLeftLimit, lTmpRight)
    
    Sort = avToProcess

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "fmodArraysFunctions.Sort", Err.Description, Erl

End Function


'----------------------------------------------------------
'-- Purpose       : Sorts a 2D array in place by a chosen column (quicksort).
'-- Prerequisites : None
'-- Invoked       : Me>SortedRowsByTextColumn ; public API
'-- Args          : avToProcess   - the 2D array (sorted in place)
'                   lMin          - the lower row bound
'                   lMax          - the upper row bound
'                   iSortedColumn - the column to sort on
'----------------------------------------------------------
Public Sub SortWithColChoice( _
    ByRef avToProcess, ByVal lMin As Long, ByVal lMax As Long, _
    ByVal iSortedColumn As Long)
    
    On Error GoTo ErrH:
    
Dim vTmp    As Variant
Dim vMid    As Variant
Dim lL      As Long
Dim lR      As Long
Dim i       As Long
    
    vMid = avToProcess((lMin + lMax) \ 2, iSortedColumn)
    
    lL = lMin
    lR = lMax
    
    Do
        Do While avToProcess(lL, iSortedColumn) < vMid: lL = lL + 1: Loop
        Do While vMid < avToProcess(lR, iSortedColumn): lR = lR - 1: Loop
        If lL <= lR Then
            For i = LBound(avToProcess, 2) To UBound(avToProcess, 2)
            vTmp = avToProcess(lL, i): avToProcess(lL, i) = avToProcess(lR, i): avToProcess(lR, i) = vTmp
            Next i
            lL = lL + 1: lR = lR - 1
        End If
    Loop While lL <= lR
    
    If lL < lMax Then Call SortWithColChoice(avToProcess, lL, lMax, iSortedColumn)
    If lMin < lR Then Call SortWithColChoice(avToProcess, lMin, lR, iSortedColumn)

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "fmodArraysFunctions.SortWithColChoice", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Sorts a small 1-D array of values ascending, in place
'-- Prerequisites : avValues is a 1-D array
'-- Invoked       : public API
'-- Args          : avValues - the vector to sort
'-- N.B           : insertion sort on purpose : the caller passes the levels present on the
'                   map, a handful of values. The quicksort would carry its recursion cost
'                   for four items - and it was costing a full 35 000-row pass to get them
'----------------------------------------------------------
Public Sub SortVectorAscending(ByRef avValues As Variant)

    On Error GoTo ErrH:

Dim i       As Long, j As Long
Dim vTmp    As Variant

    For i = LBound(avValues) + 1 To UBound(avValues)
        vTmp = avValues(i)
        j = i - 1
        Do While j >= LBound(avValues)
            If Not avValues(j) > vTmp Then Exit Do
            avValues(j + 1) = avValues(j)
            j = j - 1
        Loop
        avValues(j + 1) = vTmp
    Next i

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "fmodArraysFunctions.SortVectorAscending", Err.Description, Erl

End Sub



'----------------------------------------------------------
'-- Purpose       : Deletes the row(s) of a 2D array whose given column equals a key (uses
'                   Application.Index ; handles base-0 and base-1 arrays).
'-- Prerequisites : None
'-- Invoked       : public API
'-- Args          : avToProcess - the 2D array
'                   lColumn     - the column to test
'                   vKey        - the key value identifying the row(s) to delete
'-- Returns       : the array without the matching row(s)
'----------------------------------------------------------
Public Function DeleteRowWithColumnAndKey( _
    ByRef avToProcess(), _
    ByVal lColumn As Long, _
    ByVal vKey As Variant) As Variant
  
    On Error GoTo ErrH:

Dim avTmp(), avTmp2(), avTmp3()
Dim aRows()
Dim aColumns()
Dim lRow            As Long
Dim i               As Long, j As Long, n As Long
Dim b1stDimBase1    As Boolean, b2ndDimBase1 As Boolean


'---- As Application.index is always a base 1 array, transposes array passed in argument to base 1 if necessary
    If LBound(avToProcess, 2) = 0 Then b2ndDimBase1 = False
    If LBound(avToProcess, 1) = 0 Then
        b1stDimBase1 = False
        ReDim avTmp2(LBound(avToProcess, 1) + 1 To UBound(avToProcess, 1) + 1, LBound(avToProcess, 2) To UBound(avToProcess, 2))
        For i = LBound(avToProcess, 1) To UBound(avToProcess, 1)
            For j = LBound(avToProcess, 2) To UBound(avToProcess, 2)
                avTmp2(i + 1, j) = avToProcess(i, j)
            Next
        Next
        avToProcess = avTmp2
    Else
        b1stDimBase1 = True
    End If
    
'---- Arrays to pass to application.index

    '-- Rows to keep
    ReDim avTmp(LBound(avToProcess, 1) To UBound(avToProcess, 1))
    n = LBound(avToProcess, 1)
    For lRow = LBound(avToProcess, 1) To UBound(avToProcess, 1)
        If avToProcess(lRow, lColumn) <> vKey Then
            avTmp(n) = lRow
            n = n + 1
        End If
    Next
    ReDim Preserve avTmp(LBound(avTmp, 1) To n - 1)
    aRows = Application.transpose(avTmp)
    
    '-- Columns to keep : all columns
    '   N.B. : Evaluate is not used to avoid error 2023
    ReDim aColumns(1 To IIf(LBound(avToProcess, 2) = 0, 1, 0) + UBound(avToProcess, 2))
    For i = 1 To IIf(LBound(avToProcess, 2) = 0, 1, 0) + UBound(avToProcess, 2)
        aColumns(i) = i
    Next i


'---- Final array
    avTmp3 = Application.index(avToProcess, aRows, aColumns)
    '-- Converts avTmp3 to 2D array if necessary
    On Error Resume Next
    Dim v
    v = LBound(avTmp3, 2)
    If Err.Number <> 0 Then
        On Error GoTo ErrH:
        avTmp2 = avTmp3
        Err.Clear
        ReDim avTmp3(1 To 1, LBound(avTmp2, 1) To UBound(avTmp2, 1))
        For i = LBound(avTmp2, 1) To UBound(avTmp2, 1)
            avTmp3(1, i) = avTmp2(i)
        Next
    Else
        On Error GoTo ErrH:
    End If
   
    If Not b1stDimBase1 Then
        If Not b2ndDimBase1 Then
            ReDim avTmp2(LBound(avTmp3, 1) - 1 To UBound(avTmp3, 1) - 1, 0 To UBound(avTmp3, 2) - LBound(avTmp3, 2))
            For i = LBound(avTmp3, 1) To UBound(avTmp3, 1)
                For j = LBound(avTmp3, 2) To UBound(avTmp3, 2)
                    avTmp2(i - 1, j - 1) = avTmp3(i, j)
                Next
            Next
        Else
            ReDim avTmp2(LBound(avTmp3, 1) - 1 To UBound(avTmp3, 1) - 1, LBound(avTmp3, 2) To UBound(avTmp3, 2))
            For i = LBound(avTmp3, 1) To UBound(avTmp3, 1)
                For j = LBound(avTmp3, 2) To UBound(avTmp3, 2)
                    avTmp2(i - 1, j) = avTmp3(i, j)
                Next
            Next
        End If
    Else
        If Not b2ndDimBase1 Then
            ReDim avTmp2(LBound(avTmp3, 1) To UBound(avTmp3, 1), 0 To UBound(avTmp3, 2) - LBound(avTmp3, 2))
            For i = LBound(avTmp3, 1) To UBound(avTmp3, 1)
                For j = LBound(avTmp3, 2) To UBound(avTmp3, 2)
                    avTmp2(i, j - 1) = avTmp3(i, j)
                Next
            Next
        Else
            avTmp2 = avTmp3
        End If
    End If
    
    DeleteRowWithColumnAndKey = avTmp2
    
    Exit Function
    
ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "fmodArraysFunctions.DeleteRowWithColumnAndKey", Err.Description, Erl
    
End Function


'----------------------------------------------------------
'-- Purpose       : Transposes a 2D array (works beyond the 65535 limit of
'                   Application.Transpose ; prefixes string cells with an apostrophe).
'-- Prerequisites : None
'-- Invoked       : gpcTable>ToSheet
'-- Args          : avToTranspose - the 2D array to transpose
'-- Returns       : the transposed array
'----------------------------------------------------------
Public Function TransposeArray(ByRef avToTranspose As Variant) As Variant

    On Error GoTo ErrH:

Dim avOut() As Variant
Dim i As Long, j As Long
Dim lRowCount As Long, lColCount As Long
Dim lFirstRow As Long, lFIRSTCOL As Long
Dim v As Variant

'---- Sets output array dimensions
    lFirstRow = LBound(avToTranspose, 1)
    lRowCount = UBound(avToTranspose, 1)
    'Ensures function works even with 1D array
    On Error Resume Next
    lColCount = 0
    lColCount = UBound(avToTranspose, 2)
    Err.Clear: On Error GoTo ErrH:
    If lColCount = 0 Then
        lFIRSTCOL = 1
        lColCount = 1
    Else
        lFIRSTCOL = LBound(avToTranspose, 2)
    End If
    ReDim avOut(lFIRSTCOL To lColCount, lFirstRow To lRowCount)
    
'---- Transposes input array
    For i = lFirstRow To lRowCount
        For j = lFIRSTCOL To lColCount
            v = avToTranspose(i, j)
            If VarType(v) = vbString Then
                avOut(j, i) = "'" & v
            Else
                avOut(j, i) = v
            End If
        Next j
    Next i
    
'---- Function return
    TransposeArray = avOut

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "fmodArraysFunctions.TransposeArray", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Flattens a single-column 2D array (as returned by fmodRangesFunctions>GetBlockAsArray)
'                   into a 1D array indexed by row. Unlike Application.Transpose it has
'                   no 255-character element limit ; unlike TransposeArray it does not
'                   prefix strings with an apostrophe (that one targets sheet writes).
'-- Prerequisites : avToFlatten is a 2D array holding exactly one column
'-- Invoked       : public API
'-- Args          : avToFlatten - the single-column 2D array
'-- Returns       : a 1D array keeping the input's row bounds
'----------------------------------------------------------
Public Function GetColumnAsFlatArray(ByRef avToFlatten As Variant) As Variant

    On Error GoTo ErrH:

Dim avOut()     As Variant
Dim i           As Long
Dim lFirstRow   As Long, lLastRow As Long
Dim lCol        As Long

    lFirstRow = LBound(avToFlatten, 1)
    lLastRow = UBound(avToFlatten, 1)
    lCol = LBound(avToFlatten, 2)

    ReDim avOut(lFirstRow To lLastRow)
    For i = lFirstRow To lLastRow
        avOut(i) = avToFlatten(i, lCol)
    Next i

    GetColumnAsFlatArray = avOut

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "fmodArraysFunctions.GetColumnAsFlatArray", Err.Description, Erl

End Function


'----------------------------------------------------------
'-- Purpose       : Appends a range of character codes to the folding table, all mapped to
'                   the same replacement letter.
'-- Prerequisites : none
'-- Invoked       : Me>InitFoldingTable
'-- Args          : lFirst, lLast - the cp1252 code range
'                   sTo           - the ASCII letter they all fold to
'-- N.B           : Chr$ on purpose, never a literal accented character : a cp1252 byte in
'                   the source is destroyed by any UTF-8 re-encoding (project invariant)
'----------------------------------------------------------
Private Sub AddFold(ByVal lFirst As Long, ByVal lLast As Long, ByVal sTo As String)

    On Error GoTo ErrH:

Dim i As Long

    For i = lFirst To lLast
        msFoldFrom = msFoldFrom & Chr$(i)
        msFoldTo = msFoldTo & sTo
    Next i

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "fmodArraysFunctions.AddFold", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Builds the accent-folding table, once per session.
'-- Prerequisites : none
'-- Invoked       : Me>CollationKey
'-- Args          : none
'----------------------------------------------------------
Private Sub InitFoldingTable()

    On Error GoTo ErrH:

    msFoldFrom = vbNullString
    msFoldTo = vbNullString

    AddFold 192, 197, "A"       'A grave, acute, circumflex, tilde, diaeresis, ring
    AddFold 199, 199, "C"       'C cedilla
    AddFold 200, 203, "E"
    AddFold 204, 207, "I"
    AddFold 208, 208, "D"       'Eth
    AddFold 209, 209, "N"
    AddFold 210, 214, "O"
    AddFold 216, 216, "O"       'O slash
    AddFold 217, 220, "U"
    AddFold 221, 221, "Y"
    AddFold 138, 138, "S"       'S caron
    AddFold 142, 142, "Z"       'Z caron
    AddFold 159, 159, "Y"       'Y diaeresis
    '-- the lowercase half is folded too : UCase$ runs first and should have removed it,
    '   but a character it fails to map would otherwise fall through unfolded
    AddFold 224, 229, "A"
    AddFold 231, 231, "C"
    AddFold 232, 235, "E"
    AddFold 236, 239, "I"
    AddFold 240, 240, "D"
    AddFold 241, 241, "N"
    AddFold 242, 246, "O"
    AddFold 248, 248, "O"
    AddFold 249, 252, "U"
    AddFold 253, 253, "Y"
    AddFold 255, 255, "Y"
    AddFold 154, 154, "S"
    AddFold 158, 158, "Z"

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "fmodArraysFunctions.InitFoldingTable", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : The sort key of a label : uppercased, ligatures expanded and accents
'                   folded onto their base letter, so a binary comparison of two keys is
'                   the alphabetical order a reader expects.
'-- Prerequisites : the module compares Binary (no Option Compare declared) - the fast-path
'                   Like below relies on it to test a code range
'-- Invoked       : Me>SortedRowsByTextColumn
'-- Args          : sText - the label
'-- Returns       : the collation key
'-- N.B           : a folding of the accents, not a locale collation : it sorts a name starting with an
'                   accented E, like the French town of Ebreuil, among the E and not after Z. The finer
'                   rules of each language are not covered, and characters outside cp1252 pass through
'                   unfolded
'----------------------------------------------------------
Public Function CollationKey(ByVal sText As String) As String

    On Error GoTo ErrH:

Dim s As String
Dim i As Long
Dim p As Long

    s = UCase$(sText)

'---- Fast path : a label holding no high character needs no folding at all, and that is
'     the overwhelming majority. One native Like beats a per-character loop
    If Not (s Like "*[!" & ChrW$(32) & "-" & ChrW$(126) & "]*") Then
        CollationKey = s
        Exit Function
    End If

    If Len(msFoldFrom) = 0 Then InitFoldingTable

'---- Ligatures first : they are the only one-to-many foldings
    s = Replace$(s, Chr$(198), "AE")        'AE ligature
    s = Replace$(s, Chr$(230), "AE")
    s = Replace$(s, Chr$(140), "OE")        'OE ligature
    s = Replace$(s, Chr$(156), "OE")
    s = Replace$(s, Chr$(223), "SS")        'sharp s
    s = Replace$(s, Chr$(222), "TH")        'thorn
    s = Replace$(s, Chr$(254), "TH")

'---- Then one-to-one, in place : the Mid statement writes over the character, where a
'     concatenation would rebuild the string at every step
    For i = 1 To Len(s)
        p = InStr(1, msFoldFrom, Mid$(s, i, 1), vbBinaryCompare)
        If p > 0 Then Mid$(s, i, 1) = Mid$(msFoldTo, p, 1)
    Next i

    CollationKey = s

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "fmodArraysFunctions.CollationKey", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Returns the rows of a 2-D array ordered alphabetically on one text
'                   column, accents folded.
'-- Prerequisites : avRows is a 2-D array ; lTextColumn is one of its columns
'-- Invoked       : public API
'-- Args          : avRows      - the rows to order (unchanged : the result is returned)
'                   lTextColumn - the column carrying the label
'-- Returns       : a new array, same bounds, rows permuted
'-- N.B           : the key is computed once per row, never inside a comparison, which would run it n log
'                   n times on a source of 35 000 French municipalities. The sort itself is the module's
'                   quicksort : a binary compare suits the keys, which are plain ASCII
'----------------------------------------------------------
Public Function SortedRowsByTextColumn(ByVal avRows As Variant, ByVal lTextColumn As Long) As Variant

    On Error GoTo ErrH:

Dim avKeys()    As Variant
Dim avSorted()  As Variant
Dim lMin        As Long, lMax As Long
Dim lColMin     As Long, lColMax As Long
Dim i           As Long, j As Long, lCol As Long

    lMin = LBound(avRows, 1): lMax = UBound(avRows, 1)
    lColMin = LBound(avRows, 2): lColMax = UBound(avRows, 2)

    If lMax <= lMin Then
        SortedRowsByTextColumn = avRows
        Exit Function
    End If

'---- Decorate
    ReDim avKeys(lMin To lMax, 1 To 2)
    For i = lMin To lMax
        avKeys(i, 1) = CollationKey(CStr(avRows(i, lTextColumn) & vbNullString))
        avKeys(i, 2) = i
    Next i

'---- Sort the keys alone : two columns carried instead of the caller's full row
    SortWithColChoice avKeys, lMin, lMax, 1

'---- Undecorate
    ReDim avSorted(lMin To lMax, lColMin To lColMax)
    For i = lMin To lMax
        j = CLng(avKeys(i, 2))
        For lCol = lColMin To lColMax
            avSorted(i, lCol) = avRows(j, lCol)
        Next lCol
    Next i

    SortedRowsByTextColumn = avSorted

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "fmodArraysFunctions.SortedRowsByTextColumn", Err.Description, Erl

End Function
