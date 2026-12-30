Attribute VB_Name = "xdevImportUserDoc"
'******************************************************************************
' MapeXlsm project - (c) B. Chevrier
' SPDX-License-Identifier: LicenseRef-MapeXlsm-1.1
' Licensed under the MapeXlsm License 1.1
' https://mapexlsm.fr/licence
' Third-party notices : see the NOTICE file
'******************************************************************************

'------------------------------------------------------------------------------
'
' Module name   : xdevImportUserDoc
' Purpose       : Dev-only. Updates the user documentation sheet of this add-in from a TSV file. The
'                 nodes are found by their NodeID and the columns by their header, never by a row
'                 number. Everything is checked before the first cell is written.
' Depends on    : fmodFilesFunctions, gpcDictionary
'
' File format   : UTF-8, tab separated, fields quoted when they hold a line break, a tab or a quote (a
'                 quote is then doubled). The first line holds the headers of the sheet : NodeID, and
'                 any of its other columns. Then one line per node to update ; the nodes the file does
'                 not name stay as they are
'
'------------------------------------------------------------------------------


'--------------------------------------
' Methods
'--------------------------------------
' Public  ImportUserDoc             ([sFile])                               : writes the texts of the file into the sheet ; a report
' Private UserDocSheet              () As Worksheet                         : the user documentation sheet, by its codename
' Private HeaderColumns             (oSheet) As gpcDictionary               : header -> column of the sheet
' Private NodeRows                  (oSheet, lIdColumn) As gpcDictionary    : NodeID -> row of the sheet
' Private ReadTsv                   (sFile) As Collection                   : the lines of the file, each a collection of fields
' Private WriteText                 (oCell, sText)                          : writes a text as it is, and checks what the cell holds
'--------------------------------------

Option Explicit

Private Const csDEFAULT_FILE        As String = "user_documentation.tsv"
Private Const csSTAGING_FOLDER      As String = "_tmp_src"
Private Const csDOCU_CODENAME       As String = "UserDoc"           ' twin of ufUserDocumentation.csDOCU_CODENAME
Private Const csCOL_NODEID          As String = "NodeID"

'----------------------------------------------------------
'-- Purpose       : Writes the texts of a TSV file into the user documentation sheet
'-- Prerequisites : none
'-- Invoked       : by hand
'-- Args          : sFile - the TSV file ; "" = user_documentation.tsv in _tmp_src, beside the add-in
'-- N.B           : an unknown header, an unknown node or a node named twice raises before anything is
'                   written. A new node needs its row first : insert it by hand with its Level and NodeID
'-- N.B           : only the cells whose text differs are written : a second run changes nothing
'----------------------------------------------------------
Public Sub ImportUserDoc(Optional ByVal sFile As String = "")

    On Error GoTo ErrH:

Dim oSheet      As Worksheet
Dim oCell       As Range
Dim oColumns    As gpcDictionary
Dim oRows       As gpcDictionary
Dim oSeen       As gpcDictionary
Dim cLines      As Collection
Dim cHeaders    As Collection
Dim cFields     As Collection
Dim sHeader     As String
Dim sNode       As String
Dim sText       As String
Dim sChanged    As String
Dim sReport     As String
Dim lIdField    As Long
Dim lLine       As Long
Dim lField      As Long
Dim lWritten    As Long

    If Len(sFile) = 0 Then sFile = ThisWorkbook.Path & Application.PathSeparator & csSTAGING_FOLDER & _
                                   Application.PathSeparator & csDEFAULT_FILE
    Set cLines = ReadTsv(sFile)
    Set oSheet = UserDocSheet()
    Set oColumns = HeaderColumns(oSheet)
    Set oRows = NodeRows(oSheet, oColumns.Item(csCOL_NODEID))

'---- pass 1 : every header and every node of the file is found in the sheet, or nothing is written
    Set cHeaders = cLines(1)
    For lField = 1 To cHeaders.Count
        sHeader = cHeaders(lField)
        If Not oColumns.Exists(sHeader) Then Err.Raise vbObjectError + 985, "xdevImportUserDoc.ImportUserDoc", _
            "The sheet has no column " & sHeader & "."
        If sHeader = csCOL_NODEID Then lIdField = lField
    Next lField
    If lIdField = 0 Then Err.Raise vbObjectError + 985, "xdevImportUserDoc.ImportUserDoc", _
        "The file has no column " & csCOL_NODEID & "."

    Set oSeen = New gpcDictionary
    For lLine = 2 To cLines.Count
        Set cFields = cLines(lLine)
        If cFields.Count <> cHeaders.Count Then Err.Raise vbObjectError + 986, "xdevImportUserDoc.ImportUserDoc", _
            "Record " & lLine & " of the file has " & cFields.Count & " fields, " & cHeaders.Count & " expected."
        sNode = cFields(lIdField)
        If Not oRows.Exists(sNode) Then Err.Raise vbObjectError + 986, "xdevImportUserDoc.ImportUserDoc", _
            "The sheet has no node " & sNode & " : insert its row first, with its Level and NodeID."
        If oSeen.Exists(sNode) Then Err.Raise vbObjectError + 986, "xdevImportUserDoc.ImportUserDoc", _
            "The file names the node " & sNode & " twice."
        oSeen.Add sNode, lLine
    Next lLine

'---- pass 2 : the texts that differ
    For lLine = 2 To cLines.Count
        Set cFields = cLines(lLine)
        sNode = cFields(lIdField)
        sChanged = vbNullString
        For lField = 1 To cHeaders.Count
            sHeader = cHeaders(lField)
            sText = cFields(lField)
            Set oCell = oSheet.Cells(oRows.Item(sNode), oColumns.Item(sHeader))
            If CStr(oCell.Value) <> sText Then
                WriteText oCell, sText
                lWritten = lWritten + 1
                sChanged = sChanged & "  " & sHeader
            End If
        Next lField
        If Len(sChanged) > 0 Then sReport = sReport & vbCrLf & "  " & sNode & " :" & sChanged
    Next lLine

    If lWritten = 0 Then
        MsgBox "Nothing to write : the " & cLines.Count - 1 & " nodes of the file are up to date in " & oSheet.Name & ".", _
               vbInformation, "xdevImportUserDoc"
    Else
        '-- the instruction comes first : a long report is cut at its end
        MsgBox lWritten & " cells written in " & oSheet.Name & ". Save the add-in now." & vbCrLf & sReport, _
               vbInformation, "xdevImportUserDoc"
    End If

    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "xdevImportUserDoc.ImportUserDoc", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : The user documentation sheet of this add-in
'-- Prerequisites : none
'-- Invoked       : Me>ImportUserDoc
'-- Args          : none
'-- Returns       : the sheet, found by its codename ; raises when it is missing
'----------------------------------------------------------
Private Function UserDocSheet() As Worksheet

    On Error GoTo ErrH:

Dim oSheet As Worksheet

    For Each oSheet In ThisWorkbook.Worksheets
        If oSheet.CodeName = csDOCU_CODENAME Then
            Set UserDocSheet = oSheet
            Exit Function
        End If
    Next oSheet
    Err.Raise vbObjectError + 984, "xdevImportUserDoc.UserDocSheet", _
        "No sheet with the codename " & csDOCU_CODENAME & " in this add-in."

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "xdevImportUserDoc.UserDocSheet", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : The columns of the sheet, by header
'-- Prerequisites : the headers are on row 1, without a gap
'-- Invoked       : Me>ImportUserDoc
'-- Args          : oSheet - the user documentation sheet
'-- Returns       : header -> column number ; raises without a NodeID column
'----------------------------------------------------------
Private Function HeaderColumns(ByVal oSheet As Worksheet) As gpcDictionary

    On Error GoTo ErrH:

Dim oColumns    As gpcDictionary
Dim lColumn     As Long

    Set oColumns = New gpcDictionary
    lColumn = 1
    Do While Len(CStr(oSheet.Cells(1, lColumn).Value)) > 0
        oColumns.Add CStr(oSheet.Cells(1, lColumn).Value), lColumn
        lColumn = lColumn + 1
    Loop
    If Not oColumns.Exists(csCOL_NODEID) Then Err.Raise vbObjectError + 984, "xdevImportUserDoc.HeaderColumns", _
        "The sheet " & oSheet.Name & " has no column " & csCOL_NODEID & "."

    Set HeaderColumns = oColumns

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "xdevImportUserDoc.HeaderColumns", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : The rows of the sheet, by node
'-- Prerequisites : none
'-- Invoked       : Me>ImportUserDoc
'-- Args          : oSheet    - the user documentation sheet
'                   lIdColumn - its NodeID column
'-- Returns       : NodeID -> row number ; raises when a node has two rows
'----------------------------------------------------------
Private Function NodeRows(ByVal oSheet As Worksheet, ByVal lIdColumn As Long) As gpcDictionary

    On Error GoTo ErrH:

Dim oRows   As gpcDictionary
Dim sNode   As String
Dim lRow    As Long
Dim lLast   As Long

    Set oRows = New gpcDictionary
    lLast = oSheet.UsedRange.Row + oSheet.UsedRange.Rows.Count - 1
    For lRow = 2 To lLast
        sNode = CStr(oSheet.Cells(lRow, lIdColumn).Value)
        If Len(sNode) > 0 Then
            If oRows.Exists(sNode) Then Err.Raise vbObjectError + 984, "xdevImportUserDoc.NodeRows", _
                "The node " & sNode & " has two rows, " & oRows.Item(sNode) & " and " & lRow & "."
            oRows.Add sNode, lRow
        End If
    Next lRow

    Set NodeRows = oRows

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "xdevImportUserDoc.NodeRows", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Reads a TSV file, quoted fields included
'-- Prerequisites : none
'-- Invoked       : Me>ImportUserDoc
'-- Args          : sFile - the file, in UTF-8
'-- Returns       : the records, headers first, each a collection of String fields ; blank lines are skipped
'-- N.B           : the line breaks inside a field come back as vbLf, what an Excel cell holds, even when
'                   an editor saved them as vbCrLf
'----------------------------------------------------------
Private Function ReadTsv(ByVal sFile As String) As Collection

    On Error GoTo ErrH:

Dim cRecords    As Collection
Dim cFields     As Collection
Dim sText       As String
Dim sField      As String
Dim sNext       As String
Dim lPos        As Long
Dim lStart      As Long
Dim lQuote      As Long

    If Len(Dir$(sFile)) = 0 Then Err.Raise vbObjectError + 987, "xdevImportUserDoc.ReadTsv", _
        "File not found : " & sFile

    '-- a final line break ends the last record in every case
    sText = ReadFileUtf8(sFile) & vbLf

    Set cRecords = New Collection
    Set cFields = New Collection
    lPos = 1
    Do While lPos <= Len(sText)

        sField = vbNullString
        If Mid$(sText, lPos, 1) = """" Then
            '-- a quoted field ends on a quote that no other quote follows
            lPos = lPos + 1
            Do
                lQuote = InStr(lPos, sText, """")
                If lQuote = 0 Then Err.Raise vbObjectError + 987, "xdevImportUserDoc.ReadTsv", _
                    "Record " & cRecords.Count + 1 & " of the file : a quoted field is never closed."
                sField = sField & Mid$(sText, lPos, lQuote - lPos)
                lPos = lQuote + 1
                If Mid$(sText, lPos, 1) <> """" Then Exit Do
                sField = sField & """"
                lPos = lPos + 1
            Loop
            sField = Replace(sField, vbCrLf, vbLf)
        Else
            lStart = lPos
            Do While InStr(1, vbTab & vbCr & vbLf, Mid$(sText, lPos, 1)) = 0
                lPos = lPos + 1
            Loop
            sField = Mid$(sText, lStart, lPos - lStart)
        End If
        cFields.Add sField

        sNext = Mid$(sText, lPos, 1)
        If InStr(1, vbTab & vbCr & vbLf, sNext) = 0 Then Err.Raise vbObjectError + 987, "xdevImportUserDoc.ReadTsv", _
            "Record " & cRecords.Count + 1 & " of the file : text after the closing quote of a field."
        lPos = lPos + 1
        If sNext <> vbTab Then
            If sNext = vbCr And Mid$(sText, lPos, 1) = vbLf Then lPos = lPos + 1
            If cFields.Count > 1 Or Len(sField) > 0 Then cRecords.Add cFields
            Set cFields = New Collection
        End If
    Loop

    If cRecords.Count < 2 Then Err.Raise vbObjectError + 987, "xdevImportUserDoc.ReadTsv", _
        "The file holds no node : " & sFile

    Set ReadTsv = cRecords

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "xdevImportUserDoc.ReadTsv", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Writes a text into a cell as it is
'-- Prerequisites : none
'-- Invoked       : Me>ImportUserDoc
'-- Args          : oCell - the cell ; sText - the text
'-- N.B           : a leading = + - @ or ' would be read as a formula or a prefix : an apostrophe, which the
'                   cell does not count as text, protects it. A cell in the Text format needs none, and
'                   would show it
'-- N.B           : raises when the cell does not hold the text once written : Excel may read a short one as
'                   a date or a number
'----------------------------------------------------------
Private Sub WriteText(ByVal oCell As Range, ByVal sText As String)

    On Error GoTo ErrH:

    If Len(sText) > 0 And oCell.NumberFormat <> "@" And InStr(1, "=+-@'", Left$(sText, 1)) > 0 Then
        oCell.Value = "'" & sText
    Else
        oCell.Value = sText
    End If
    If CStr(oCell.Value) <> sText Then Err.Raise vbObjectError + 988, "xdevImportUserDoc.WriteText", _
        "The cell " & oCell.Address(False, False) & " does not hold the text written into it."

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "xdevImportUserDoc.WriteText", Err.Description, Erl

End Sub
