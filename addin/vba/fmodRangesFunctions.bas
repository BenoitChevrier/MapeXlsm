Attribute VB_Name = "fmodRangesFunctions"
'******************************************************************************
' MapeXlsm project - (c) B. Chevrier
' SPDX-License-Identifier: LicenseRef-MapeXlsm-1.1
' Licensed under the MapeXlsm License 1.1
' https://mapexlsm.fr/licence
' Third-party notices : see the NOTICE file
'******************************************************************************

'------------------------------------------------------------------------------
'
' Module name   :   fmodRangesFunctions
' Purpose       :   worksheet blocks helpers : where a table written on a sheet ends, and reading it as an array
'                   and a cell value as locale-independent text
' Depends on    :   none
'
' N.B           :   one rule bounds a table read from a sheet: its columns are the run of non-empty header cells ;
'                   its rows end at the first row that is empty across the whole width of the block.
'
'------------------------------------------------------------------------------


'--------------------------------------
' Methods
'--------------------------------------
' Public  LastRunColumn             (ByRef rFirstCell As Range) As Long                 : the last column of the run of non-empty cells right of a cell
' Public  LastBlockRow              (ByRef oSheet As Worksheet, _
'                                    ByVal lInitRow As Long, _
'                                    ByVal lInitColumn As Long, _
'                                    ByVal lLastColumn As Long) As Long                 : the last row of a block, before its first all-empty row
' Public  GetBlockAsArray           (ByRef oSheet As Worksheet, _
'                                    ByVal lInitRow As Long, _
'                                    ByVal lInitColumn As Long, _
'                                    Optional ByVal lLastRow As Long, _
'                                    Optional ByVal lLastColumn As Long, _
'                                    Optional ByVal bValue2 As Boolean) As Variant      : a block of a sheet as a 1-based 2D array, always
' Public  CellValueAsText           (ByVal vValue As Variant) As String                 : a cell value as locale-independent text
'--------------------------------------

Option Explicit


'----------------------------------------------------------
'-- Purpose       : The last column of the run of non-empty cells that starts right of a cell -
'                   the header rule of a table
'-- Prerequisites : none
'-- Invoked       : public API
'-- Args          : rFirstCell - the first cell of the run ; its own content is not tested
'-- Returns       : the column of the last non-empty cell of the run ; the column of rFirstCell
'                   when the cell right of it is empty
'-- N.B           : the walk stops at the first empty cell : a header further right, past a gap,
'                   is not part of the table. "Empty" is Value2 = "", the test gpcTable>FromSheet
'                   always made
'----------------------------------------------------------
Public Function LastRunColumn(ByRef rFirstCell As Range) As Long

    On Error GoTo ErrH:

Dim lOffset As Long
Dim lMaxOffset As Long

    lMaxOffset = rFirstCell.Parent.Columns.Count - rFirstCell.Column
    lOffset = 0
    Do While lOffset < lMaxOffset
        If rFirstCell.Offset(0, lOffset + 1).Value2 = "" Then Exit Do
        lOffset = lOffset + 1
    Loop
    LastRunColumn = rFirstCell.Column + lOffset

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "fmodRangesFunctions.LastRunColumn", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : The last row of a block : the last row before the first row that is empty
'                   across the block's own columns
'-- Prerequisites : lInitColumn <= lLastColumn
'-- Invoked       : public API
'-- Args          : oSheet      - the sheet
'                   lInitRow    - the first row of the block (its first data row : a header row
'                                 would make an empty table look like a one-row table)
'                   lInitColumn - the first column of the block
'                   lLastColumn - the last column of the block
'-- Returns       : the row ; lInitRow - 1 when the block is empty (its first row is all empty)
'-- N.B           : the walk is strictly local : it never looks past the first all-empty row, so a
'                   block stacked lower in the same columns is never swallowed, whatever its size
'                   or distance. A hole in one column never ends the block - only a whole empty row.
'                   COM cost is size-independent : one row-CountA + one row-Find + one End(xlDown)
'                   per ragged "step" (a rectangular table = one step, ~5 calls)
'----------------------------------------------------------
Public Function LastBlockRow( _
    ByRef oSheet As Worksheet, _
    ByVal lInitRow As Long, _
    ByVal lInitColumn As Long, _
    ByVal lLastColumn As Long) As Long

    On Error GoTo ErrH:

Dim rProbe      As Range
Dim lLastRow    As Long

'---- an empty first row is an empty block
    If Application.WorksheetFunction.CountA( _
         oSheet.Range(oSheet.Cells(lInitRow, lInitColumn), _
                      oSheet.Cells(lInitRow, lLastColumn))) = 0 Then
        LastBlockRow = lInitRow - 1
        Exit Function
    End If

    lLastRow = lInitRow
    Do
        If lLastRow >= oSheet.Rows.Count Then Exit Do
        '-- is the row below the current bottom entirely empty ? then the block ends here
        If Application.WorksheetFunction.CountA( _
             oSheet.Range(oSheet.Cells(lLastRow + 1, lInitColumn), _
                          oSheet.Cells(lLastRow + 1, lLastColumn))) = 0 Then Exit Do
        '-- no : the block continues - extend along a non-empty column of that row. Any one will
        '   do : a contiguous run in one column can only cross rows that are not empty
        Set rProbe = oSheet.Range(oSheet.Cells(lLastRow + 1, lInitColumn), _
                                  oSheet.Cells(lLastRow + 1, lLastColumn)) _
                     .Find(What:="*", LookIn:=xlFormulas, LookAt:=xlPart)
        If rProbe.Row >= oSheet.Rows.Count Then
            lLastRow = rProbe.Row                    'the last row of the sheet : nothing below
        ElseIf oSheet.Cells(rProbe.Row + 1, rProbe.Column).Value2 = vbNullString Then
            lLastRow = rProbe.Row                    'single-row step (End(xlDown) would jump the gap)
        Else
            lLastRow = oSheet.Cells(rProbe.Row, rProbe.Column).End(xlDown).Row
        End If
    Loop

    LastBlockRow = lLastRow

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "fmodRangesFunctions.LastBlockRow", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : A block of a sheet as a 2D array, bounded by Me>LastRunColumn and
'                   Me>LastBlockRow when its last row or column is not given
'-- Prerequisites : none
'-- Invoked       : public API
'-- Args          : oSheet      - the sheet
'                   lInitRow    - the first row read (a header row, when the caller wants it)
'                   lInitColumn - the first column read
'                   lLastRow    - optional ; 0 = the last row of the block, by Me>LastBlockRow
'                                 walked from lInitRow
'                   lLastColumn - optional ; 0 = the last column of the run that starts at
'                                 (lInitRow, lInitColumn), by Me>LastRunColumn : pass a header
'                                 row, or pass the column
'                   bValue2     - optional ; True reads Value2 (no Date or Currency conversion),
'                                 False (default) reads Value
'-- Returns       : a 1-based 2D array, always - a single cell, which Range.Value returns as a
'                   scalar, comes back as a 1 x 1 array
'-- N.B           : an empty block comes back as one row of Empty, the convention of
'                   gpcTable>FromSheet : never a scalar, never a jump to the next block
'-- N.B           : a filtered sheet is shown in full first (ShowAllData), which changes the user's view.
'                   The test is FilterMode, not AutoFilterMode : ShowAllData raises on a sheet whose
'                   AutoFilter filters nothing
'----------------------------------------------------------
Public Function GetBlockAsArray( _
    ByRef oSheet As Worksheet, _
    ByVal lInitRow As Long, _
    ByVal lInitColumn As Long, _
    Optional ByVal lLastRow As Long, _
    Optional ByVal lLastColumn As Long, _
    Optional ByVal bValue2 As Boolean = False) As Variant

    On Error GoTo ErrH:

Dim rBlock      As Range
Dim vValues     As Variant
Dim avOneCell(1 To 1, 1 To 1) As Variant

    With oSheet
        If .FilterMode Then .ShowAllData
        If lLastColumn = 0 Then lLastColumn = LastRunColumn(.Cells(lInitRow, lInitColumn))
        If lLastRow = 0 Then
            lLastRow = LastBlockRow(oSheet, lInitRow, lInitColumn, lLastColumn)
            If lLastRow < lInitRow Then lLastRow = lInitRow     'an empty block : one row of Empty
        End If
        Set rBlock = .Range(.Cells(lInitRow, lInitColumn), .Cells(lLastRow, lLastColumn))
    End With

    If bValue2 Then vValues = rBlock.Value2 Else vValues = rBlock.Value

    If IsArray(vValues) Then
        GetBlockAsArray = vValues
    Else
        avOneCell(1, 1) = vValues
        GetBlockAsArray = avOneCell
    End If

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "fmodRangesFunctions.GetBlockAsArray", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : A cell value read through .Value, as text that does not depend on the locale :
'                   a date as yyyy-mm-dd, anything else as its trimmed text
'-- Prerequisites : none
'-- Invoked       : mxMapBackupSheet>LoadSettingsMapSourceSettings ; mxMapsCodeListsSheet>ReadSheet ;
'                   mxMapSourceSheet>GetSettingsMapAddInAddingDate, >GetSettingsMapCreditSourceLastModified,
'                   >GetSettingsMapCreditSourceLastModifiedInAddIn
'-- Args          : vValue - the value as .Value returns it
'-- Returns       : the text ; an empty string for an empty cell
'-- N.B           : CStr of a date follows the locale, and Excel reads a date string written by VBA
'                   as mm/dd. Format$ with dashes is locale-independent
'----------------------------------------------------------
Public Function CellValueAsText(ByVal vValue As Variant) As String

    On Error GoTo ErrH:

    If VarType(vValue) = vbDate Then
        CellValueAsText = Format$(vValue, "yyyy-mm-dd")
    Else
        CellValueAsText = Trim$(CStr(vValue & vbNullString))
    End If

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "fmodRangesFunctions.CellValueAsText", Err.Description, Erl

End Function

