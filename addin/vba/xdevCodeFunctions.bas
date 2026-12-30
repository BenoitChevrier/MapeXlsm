Attribute VB_Name = "xdevCodeFunctions"
'******************************************************************************
' MapeXlsm project - (c) B. Chevrier
' SPDX-License-Identifier: LicenseRef-MapeXlsm-1.1
' Licensed under the MapeXlsm License 1.1
' https://mapexlsm.fr/licence
' Third-party notices : see the NOTICE file
'******************************************************************************

'------------------------------------------------------------------------------
'
' Module name   :   xdevCodeFunctions
' Purpose       :   code handling helpers
' Depends on    :   gpcDictionary
'
'------------------------------------------------------------------------------

Option Explicit

#If mxDEBUG = 1 Then

' Home-made VBIDE enum values (late binding : no MS VBA Extensibility reference needed)
'-- vbext_ComponentType
Private Const clVBExt_ct_StdModule      As Long = 1
Private Const clVBExt_ct_ClassModule    As Long = 2
Private Const clVBExt_ct_MSForm         As Long = 3
Private Const clVBExt_ct_Document       As Long = 100
'-- vbext_ProcKind
Private Const clVBExt_pk_Proc           As Long = 0
Private Const clVBExt_pk_Let            As Long = 1
Private Const clVBExt_pk_Set            As Long = 2
Private Const clVBExt_pk_Get            As Long = 3


'--------------------------------------
' Methods
'--------------------------------------

'----------------------------------------------------------
'-- Purpose       : Whether Excel runs as 32 or 64 bits, told by Application.Hinstance
'-- Prerequisites : none
'-- Invoked       : -
'-- Args          : none
'-- Returns       : 32 or 64
'----------------------------------------------------------
Private Function ExcelBitness() As Byte
    Dim vHinstance As Variant

    On Error Resume Next
    vHinstance = Application.Hinstance
    ExcelBitness = IIf(Err = 0, 32, 64)
End Function

'----------------------------------------------------------
'-- Purpose       : Writes into the active sheet each module's name (column A) followed by its
'                   procedure declaration lines (column B)
'-- Prerequisites : none
'-- Invoked       : -
'-- Args          : none
'----------------------------------------------------------
Private Sub ListProcVariables()

    '1 => Standard module
    '2 => Class module
    '3 => UserForm
    '100 => ThisWorkbook + Sheet

    Dim CollectionModule As Object
    Dim Module As Object
    Dim tbl
    Dim Pos As Integer
    Dim i As Integer
    Dim j As Integer
    Dim k As Integer
    On Error Resume Next

    'defines in an array the words to search for, to adapt
    tbl = Array("Public Sub", "Private Sub", _
                "Public Function", "Private Function", _
                "Private Property Set", "Private Property Let", "Private Property Get", _
                "Public Property Set", "Public Property Let", "Public Property Get")

    Set CollectionModule = ThisWorkbook.VBProject.VBComponents

    For Each Module In CollectionModule

        'Standard, class and UserForm modules
        Select Case Module.Type

            Case 1, 2, 3

                k = k + 1
                'writes the module name in column A
                Range("A" & k) = Module.Name: Range("A" & k).Font.Bold = True

                'searches for the lines starting with the names in the array
                With Module.CodeModule
                    For i = 0 To UBound(tbl)
                        For j = 1 To .CountOfLines
                            Pos = InStr(.Lines(j, 1), tbl(i))
                            If Pos = 1 Then
                                k = k + 1
                                Range("B" & k) = .Lines(j, 1)
                            End If
                        Next j
                    Next i
                End With

        End Select
    Next

    Set CollectionModule = Nothing
    Set Module = Nothing
    Erase tbl

End Sub

'----------------------------------------------------------
'-- Purpose       : Dumps the header tables of every module - Properties, Methods, Events,
'                   Enumerations - onto the active sheet, one row per table row, so the whole
'                   documentation surface can be read, sorted and cross-checked at once
'-- Prerequisites : a blank sheet is active ; "Trust access to the VBA project" is granted
'-- Invoked       : dev tool, run by hand
'-- Args          : none
'-- N.B           : a header table is a comment block framed by two 38-dash bars and sitting
'                   above the first line of code of the module - Option, Implements and the
'                   form-definition block aside. The Declared column says whether the module
'                   really declares the member : filter it on False and you have the ghosts
'----------------------------------------------------------
Public Sub xdevListClassTables()

    On Error GoTo ErrH:

Dim oComp       As Object                   'VBIDE.VBComponent
Dim dctDeclared As gpcDictionary
Dim cRows       As Collection
Dim asLines()   As String
Dim av()        As Variant
Dim vRow        As Variant
Dim sModule     As String, sKind As String, sTable As String
Dim lLimit      As Long, lEnd As Long
Dim i           As Long, j As Long

    Set cRows = New Collection

    For Each oComp In ThisWorkbook.VBProject.VBComponents
        If oComp.CodeModule.CountOfLines > 0 Then
            sModule = oComp.Name
            sKind = xdevTblKind(oComp.Type)
            asLines = xdevTblLines(oComp.CodeModule)
            Set dctDeclared = xdevTblDeclared(asLines)
            lLimit = xdevTblHeaderEnd(asLines) - 1

            i = 0
            Do While i <= lLimit - 2
                If xdevTblIsBar(asLines(i)) _
                   And Not xdevTblIsBar(asLines(i + 1)) _
                   And Len(xdevTblBody(asLines(i + 1))) > 0 _
                   And xdevTblIsBar(asLines(i + 2)) Then
                    sTable = xdevTblBody(asLines(i + 1))
                    lEnd = xdevTblEnd(asLines, i + 3, lLimit)
                    xdevTblRows cRows, asLines, i + 3, lEnd, sModule, sKind, sTable, dctDeclared
                    i = lEnd + 1
                Else
                    i = i + 1
                End If
            Loop
            xdevTblWarnLate asLines, lLimit + 1, sModule
        End If
    Next oComp

'---- One array, one write : never a cell at a time
    ReDim av(1 To cRows.Count + 1, 1 To 12)
    av(1, 1) = "Module": av(1, 2) = "Kind": av(1, 3) = "Table": av(1, 4) = "Section"
    av(1, 5) = "Visibility": av(1, 6) = "Member": av(1, 7) = "Signature or type"
    av(1, 8) = "Access": av(1, 9) = "Description": av(1, 10) = "Declared"
    av(1, 11) = "Line": av(1, 12) = "Raw"
    i = 1
    For Each vRow In cRows
        i = i + 1
        For j = 0 To 11
            av(i, j + 1) = vRow(j)
        Next j
    Next vRow

    With ActiveSheet
        .Range("A1").Resize(UBound(av, 1), UBound(av, 2)).Value = av
        .Rows(1).Font.Bold = True
        .Columns("A:K").AutoFit
        .Columns("L").ColumnWidth = 70
        If .AutoFilterMode Then .AutoFilterMode = False
        .Range("A1").Resize(UBound(av, 1), UBound(av, 2)).AutoFilter
    End With

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "xdevCodeFunctions.xdevListClassTables", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Warns when a module hides a header table past its Option statement
'-- Invoked       : Me>xdevListClassTables
'-- Args          : lFrom - the Option line ; sModule - the module being read
'-- N.B           : the layout is the same in every module : this fires the day a table moves, rather than
'                   drop it in silence
'----------------------------------------------------------
Private Sub xdevTblWarnLate(ByRef asLines() As String, ByVal lFrom As Long, ByVal sModule As String)
Dim lTo As Long
Dim i   As Long

    lTo = xdevTblFirstCode(asLines) - 2
    If lTo > UBound(asLines) - 2 Then lTo = UBound(asLines) - 2

    For i = lFrom To lTo
        If xdevTblIsBar(asLines(i)) And Not xdevTblIsBar(asLines(i + 1)) _
           And Len(xdevTblBody(asLines(i + 1))) > 0 And xdevTblIsBar(asLines(i + 2)) Then
            Debug.Print "!! " & sModule & " : a header table sits past Option, line " & (i + 2) & " - not listed"
            Exit Sub
        End If
    Next i

End Sub

'----------------------------------------------------------
'-- Purpose       : The module's lines, as a 0-based array
'-- Invoked       : Me>xdevListClassTables
'----------------------------------------------------------
Private Function xdevTblLines(ByVal oCodeMod As Object) As String()   'VBIDE.CodeModule
Dim s As String
    s = oCodeMod.Lines(1, oCodeMod.CountOfLines)
    s = Replace(Replace(s, vbCrLf, vbLf), vbCr, vbLf)
    xdevTblLines = Split(s, vbLf)
End Function

'----------------------------------------------------------
'-- Purpose       : Index of the first line of code - the header tables all sit above it
'-- Invoked       : Me>xdevListClassTables
'-- N.B           : Option, Implements, Attribute and the form-definition block are not code :
'                   they may come before or after the tables
'----------------------------------------------------------
Private Function xdevTblFirstCode(ByRef asLines() As String) As Long

Dim sFirst As String
Dim i As Long

    For i = LBound(asLines) To UBound(asLines)
        sFirst = Split(Application.Trim(asLines(i)) & " ", " ")(0)
        Select Case sFirst
            Case "Public", "Private", "Friend", "Global", "Dim", "Const", "Static", _
                 "Sub", "Function", "Property", "Enum", "Type", "Declare"
                xdevTblFirstCode = i
                Exit Function
        End Select
        If Left$(sFirst, 3) = "#If" Or Left$(sFirst, 6) = "#Const" Then
            xdevTblFirstCode = i
            Exit Function
        End If
    Next i
    xdevTblFirstCode = UBound(asLines) + 1

End Function

'----------------------------------------------------------
'-- Purpose       : Last line of a table, opened at lFrom
'-- Invoked       : Me>xdevListClassTables
'-- N.B           : a bar closes the table unless it underlines a sleeve ; an empty line does
'                   not close it ; a line without a quote belongs to it when the line above
'                   ends with " _" - VBA carries a comment over
'----------------------------------------------------------
Private Function xdevTblEnd(ByRef asLines() As String, ByVal lFrom As Long, ByVal lLimit As Long) As Long

Dim sTrimmed As String
Dim i As Long

    For i = lFrom To lLimit
        sTrimmed = LTrim$(asLines(i))
        If xdevTblIsBar(asLines(i)) Then
            If i = lFrom Then xdevTblEnd = i - 1: Exit Function
            If Not xdevTblIsSleeve(asLines(i - 1)) Then xdevTblEnd = i - 1: Exit Function
        ElseIf Len(sTrimmed) = 0 Then
            'tolerated inside a table
        ElseIf Left$(sTrimmed, 2) = "''" Then
            xdevTblEnd = i - 1
            Exit Function
        ElseIf Left$(sTrimmed, 1) <> "'" Then
            If i = lFrom Then xdevTblEnd = i - 1: Exit Function
            If Right$(RTrim$(asLines(i - 1)), 2) <> " _" Then xdevTblEnd = i - 1: Exit Function
        End If
    Next i
    xdevTblEnd = lLimit

End Function

'----------------------------------------------------------
'-- Purpose       : Walks one table and adds its rows, continuation lines folded in
'-- Invoked       : Me>xdevListClassTables
'-- Args          : cRows - [in/out] the collected rows ; lFrom, lTo - the table's extent
'----------------------------------------------------------
Private Sub xdevTblRows(ByRef cRows As Collection, ByRef asLines() As String, _
                        ByVal lFrom As Long, ByVal lTo As Long, _
                        ByVal sModule As String, ByVal sKind As String, ByVal sTable As String, _
                        ByRef dctDeclared As gpcDictionary)

Dim sSection    As String, sLogical As String, sRaw As String
Dim lRowLine    As Long
Dim i           As Long

    For i = lFrom To lTo
        If xdevTblIsBar(asLines(i)) Then
            'a sleeve underline : never a row, and it closes nothing here
        ElseIf xdevTblIsSleeve(asLines(i)) Then
            xdevTblAddRow cRows, sModule, sKind, sTable, sSection, sLogical, sRaw, lRowLine, dctDeclared
            sLogical = vbNullString
            sSection = Trim$(Replace(xdevTblBody(asLines(i)), "=", " "))
        ElseIf xdevTblIsRowStart(asLines(i)) Then
            xdevTblAddRow cRows, sModule, sKind, sTable, sSection, sLogical, sRaw, lRowLine, dctDeclared
            sLogical = xdevTblBody(asLines(i))
            sRaw = asLines(i)
            lRowLine = i + 1
        ElseIf Len(sLogical) > 0 And Len(Trim$(asLines(i))) > 0 And Not xdevTblIsBar(asLines(i)) Then
            sLogical = sLogical & " " & Trim$(Replace(LTrim$(asLines(i)), "'", " ", 1, 1))
        End If
    Next i
    xdevTblAddRow cRows, sModule, sKind, sTable, sSection, sLogical, sRaw, lRowLine, dctDeclared

End Sub

'----------------------------------------------------------
'-- Purpose       : Splits one logical table row and adds it - twice for a paired row
'-- Invoked       : Me>xdevTblRows
'-- Args          : cRows - [in/out] the collected rows ; sLogical - the row, continuations
'                   folded in ; lLine - where it starts ; sRaw - its first line, kept as is
'-- N.B           : three shapes coexist. A method row carries its visibility first ; an
'                   Enumerations or Constants row carries a keyword the signature column then
'                   holds ; a property row opens on the member and gives its type then its
'                   access. The padding before the colon is what isolates the description
'----------------------------------------------------------
Private Sub xdevTblAddRow(ByRef cRows As Collection, _
                          ByVal sModule As String, ByVal sKind As String, ByVal sTable As String, _
                          ByVal sSection As String, ByVal sLogical As String, ByVal sRaw As String, _
                          ByVal lLine As Long, ByRef dctDeclared As gpcDictionary)

Dim asTokens()  As String
Dim asPair()    As String
Dim sHead       As String, sDesc As String
Dim sVis        As String, sMember As String, sSig As String, sAccess As String
Dim lPos        As Long, lFirst As Long
Dim i           As Long

    If Len(Trim$(sLogical)) = 0 Then Exit Sub

'---- The description, past the colon the padding isolates
    lPos = InStr(sLogical, "  :")
    If lPos = 0 Then lPos = InStr(sLogical, " : ")
    If lPos > 0 Then
        sDesc = Trim$(Mid$(sLogical, InStr(lPos, sLogical, ":") + 1))
        sHead = Left$(sLogical, lPos - 1)
    Else
        sHead = sLogical
    End If
    sHead = Application.Trim(Replace(sHead, " _", " "))
    If Len(sHead) = 0 Then Exit Sub
    If LCase$(sHead) = "none" Then Exit Sub

'---- Visibility, then the kind of what the row declares
    asTokens = Split(sHead, " ")
    Select Case asTokens(0)
        Case "Public", "Private", "Friend"
            sVis = asTokens(0)
            lFirst = 1
            If UBound(asTokens) >= 1 Then
                Select Case asTokens(1)
                    Case "Sub", "Function", "Event":    lFirst = 2
                    Case "Property":                    lFirst = 3
                    '-- an Enumerations or Constants table names a declaration, not a procedure :
                    '   its keyword is what the signature column then carries
                    Case "Enum", "Const", "Type":       lFirst = 2: sSig = asTokens(1)
                End Select
            End If
        Case Else
            lFirst = 0
    End Select
    If lFirst > UBound(asTokens) Then Exit Sub

    sMember = asTokens(lFirst)
    lPos = InStr(sMember, "(")
    If lPos > 0 Then sMember = Left$(sMember, lPos - 1)

'---- What follows the member : its signature, or its type and access on a property row
    If Len(sSig) = 0 Then sSig = Trim$(Mid$(sHead, InStr(sHead, sMember) + Len(sMember)))
    If Len(sVis) = 0 Then
        sSig = vbNullString
        For i = lFirst + 1 To UBound(asTokens)
            If Left$(asTokens(i), 4) = "Read" Then
                sAccess = asTokens(i)
                If sAccess = "Read" And i < UBound(asTokens) Then sAccess = "Read " & asTokens(i + 1)
                Exit For
            End If
            If Len(sSig) = 0 Then sSig = asTokens(i)
        Next i
    End If

'---- A paired row names two members and describes them once
    If InStr(sMember, "/") = 0 And InStr(sSig, "/") > 0 And InStr(sSig, "(") = 0 Then
        asPair = Split(sSig, "/")
        For i = LBound(asPair) To UBound(asPair)
            If Len(Trim$(asPair(i))) > 0 Then
                cRows.Add Array(sModule, sKind, sTable, sSection, sVis, Trim$(asPair(i)), _
                                vbNullString, sAccess, sDesc, _
                                dctDeclared.Exists(LCase$(Trim$(asPair(i)))), lLine, sRaw)
            End If
        Next i
    End If

    cRows.Add Array(sModule, sKind, sTable, sSection, sVis, sMember, sSig, sAccess, sDesc, _
                    dctDeclared.Exists(LCase$(sMember)), lLine, sRaw)

End Sub
'----------------------------------------------------------
'-- Purpose       : Every member the module declares, lower-cased - the Declared column reads it
'-- Invoked       : Me>xdevListClassTables
'-- Args          : asLines - the module's lines
'-- Returns       : a gpcDictionary, member name (lower case) -> the line that declares it
'-- N.B           : enumerations and types are collected too : an Enumerations table would
'                   otherwise read as a table of ghosts
'----------------------------------------------------------
Private Function xdevTblDeclared(ByRef asLines() As String) As gpcDictionary

Dim dct         As gpcDictionary
Dim asTokens()  As String
Dim sName       As String
Dim lFirst      As Long, lPos As Long
Dim i           As Long

    Set dct = New gpcDictionary

    For i = LBound(asLines) To UBound(asLines)
        asTokens = Split(Application.Trim(asLines(i)) & " ", " ")
        lFirst = -1
        Select Case asTokens(0)
            Case "Public", "Private", "Friend", "Global"
                lFirst = 1
            Case "Sub", "Function", "Property", "Event", "Enum", "Type"
                lFirst = 0
        End Select

        If lFirst >= 0 And UBound(asTokens) > lFirst Then
            If asTokens(lFirst) = "Static" Then lFirst = lFirst + 1
            sName = vbNullString
            Select Case asTokens(lFirst)
                Case "Sub", "Function", "Event", "Enum", "Type"
                    If UBound(asTokens) >= lFirst + 1 Then sName = asTokens(lFirst + 1)
                Case "Property"
                    If UBound(asTokens) >= lFirst + 2 Then sName = asTokens(lFirst + 2)
            End Select
            If Len(sName) > 0 Then
                lPos = InStr(sName, "(")
                If lPos > 0 Then sName = Left$(sName, lPos - 1)
                If Not dct.Exists(LCase$(sName)) Then dct.Add LCase$(sName), i + 1
            End If
        End If
    Next i

    Set xdevTblDeclared = dct

End Function

'----------------------------------------------------------
'-- Purpose       : The three shape tests of a table, and the component kind
'-- Invoked       : Me>xdevListClassTables, >xdevTblEnd, >xdevTblRows
'----------------------------------------------------------
'-- N.B : any dash-only comment line - the table frames, and the shorter rules that underline
'         a sleeve. Telling them apart is the caller's job : a table opens on a bar followed by
'         a named line and another bar, and closes on the first bar that underlines nothing
Private Function xdevTblIsBar(ByVal sLine As String) As Boolean
Dim sBody As String
    sBody = LTrim$(sLine)
    If Left$(sBody, 2) <> "'-" Then Exit Function
    sBody = Mid$(RTrim$(sBody), 2)
    xdevTblIsBar = (Len(sBody) >= 3 And Len(Replace(sBody, "-", "")) = 0)
End Function

Private Function xdevTblIsSleeve(ByVal sLine As String) As Boolean
    xdevTblIsSleeve = (Left$(xdevTblBody(sLine), 3) = "===")
End Function

'----------------------------------------------------------
'-- Purpose       : True when a comment line opens a table row - its text starts at the quote
'-- Prerequisites : none
'-- Invoked       : Me>xdevTblRows
'-- Args          : sLine - the line to test
'-- Returns       : True for a row start, False for a continuation or a blank comment
'----------------------------------------------------------
Private Function xdevTblIsRowStart(ByVal sLine As String) As Boolean
Dim sBody As String
    sBody = LTrim$(sLine)
    If Left$(sBody, 1) <> "'" Then Exit Function
    sBody = Mid$(sBody, 2)
    If Len(Trim$(sBody)) = 0 Then Exit Function
    xdevTblIsRowStart = (Len(sBody) - Len(LTrim$(sBody)) <= 3)
End Function

'----------------------------------------------------------
'-- Purpose       : The text of a comment line, quote and padding removed
'-- Prerequisites : none
'-- Invoked       : Me>xdevListClassTables, >xdevTblIsSleeve, >xdevTblRows, >xdevTblWarnLate
'-- Args          : sLine - the line to read
'-- Returns       : its text, trimmed
'----------------------------------------------------------
Private Function xdevTblBody(ByVal sLine As String) As String
Dim sBody As String
    sBody = LTrim$(sLine)
    If Left$(sBody, 1) = "'" Then sBody = Mid$(sBody, 2)
    xdevTblBody = Trim$(sBody)
End Function

'----------------------------------------------------------
'-- Purpose       : The nature of a component, read off its VBIDE type
'-- Prerequisites : none
'-- Invoked       : Me>xdevListClassTables
'-- Args          : lType - the vbext_ComponentType value
'-- Returns       : module, class, form, document, or other
'----------------------------------------------------------
Private Function xdevTblKind(ByVal lType As Long) As String
    Select Case lType                           'VBIDE.vbext_ComponentType
        Case 1:   xdevTblKind = "module"
        Case 2:   xdevTblKind = "class"
        Case 3:   xdevTblKind = "form"
        Case 100: xdevTblKind = "document"
        Case Else: xdevTblKind = "other"
    End Select
End Function

'----------------------------------------------------------
'-- Purpose       : Index of the line that closes the header - the first Option statement
'-- Invoked       : Me>xdevListClassTables
'-- N.B           : the header tables sit between the licence banner and Option Explicit. A module
'                   carrying no Option statement, like Documentation, falls back on its first line of code
'----------------------------------------------------------
Private Function xdevTblHeaderEnd(ByRef asLines() As String) As Long
Dim i As Long

    For i = LBound(asLines) To UBound(asLines)
        If Split(Application.Trim(asLines(i)) & " ", " ")(0) = "Option" Then
            xdevTblHeaderEnd = i
            Exit Function
        End If
    Next i
    xdevTblHeaderEnd = xdevTblFirstCode(asLines)

End Function

'----------------------------------------------------------
'-- Purpose       : Copies a module from one workbook to another, through a temporary export file
'-- Prerequisites : none
'-- Invoked       : Me>CopyModules
'-- Args          : SourceWB      - the source workbook
'                   strModuleName - the module
'                   TargetWB      - the target workbook
'----------------------------------------------------------
Private Sub CopyModule(SourceWB As Workbook, strModuleName As String, _
    TargetWB As Workbook)
' copies a module from one workbook to another
' example: CopyModule Workbooks("Book1.xls"), "Module1", Workbooks("Book2.xls")
Dim strFolder As String, strTempFile As String
    strFolder = SourceWB.Path
    If Len(strFolder) = 0 Then strFolder = CurDir
    strFolder = strFolder & "\"
    strTempFile = strFolder & "~tmpexport.bas"
    On Error Resume Next
    SourceWB.VBProject.VBComponents(strModuleName).Export strTempFile
    TargetWB.VBProject.VBComponents.Import strTempFile
    Kill strTempFile
    On Error GoTo 0
End Sub

'----------------------------------------------------------
'-- Purpose       : Copies every standard module of the add-in into the active workbook
'-- Prerequisites : none
'-- Invoked       : -
'-- Args          : none
'----------------------------------------------------------
Private Sub CopyModules()

Dim vbc As Object ' VBComponent

For Each vbc In ThisWorkbook.VBProject.VBComponents
    If vbc.Type = clVBExt_ct_StdModule Then CopyModule ThisWorkbook, vbc.Name, ActiveWorkbook
Next

End Sub

'----------------------------------------------------------
'-- Purpose       : Lists into the active sheet every code line holding a search text (here "width") ;
'                   the replacement itself is commented out
'-- Prerequisites : none
'-- Invoked       : -
'-- Args          : none
'----------------------------------------------------------
Private Sub ReplaceTextInCodeModules()

Dim vbComp As Object 'VBIDE.VBComponent
Dim vArr()
Dim FIND_WHAT As String
Dim REPLACE_WITH As String
Dim message As String
Dim lineNum As Long, thisLine As String
Dim numFound As Long
Dim i As Long


    'vArr = ThisWorkbook.Worksheets("Localized_Strings").Range("A1:Z277").Value

    FIND_WHAT = "width" 'vArr(i, 9)

    numFound = 0

    For Each vbComp In ThisWorkbook.VBProject.VBComponents
        With vbComp.CodeModule
            For lineNum = 1 To .CountOfLines
                thisLine = .Lines(lineNum, 1)
                If InStr(1, thisLine, FIND_WHAT, vbTextCompare) > 0 Then
                    'message = message & ThisWorkbook.Name & " | " & VBComp.Name & " | Line #" & lineNum & vbNewLine
                    message = vbComp.Name & " | Line #" & lineNum
                    '.ReplaceLine lineNum, Replace(thisLine, FIND_WHAT, REPLACE_WITH, , , vbTextCompare)
                    ReDim Preserve vArr(0 To numFound)
                    vArr(numFound) = message
                    numFound = numFound + 1
                End If
            Next lineNum
        End With
    Next vbComp

    'Debug.Print "Found: " & numFound
    If message <> "" Then
        'Debug.Print message
        ActiveSheet.Range("A1").Resize(UBound(vArr, 1)) = Application.transpose(vArr)
    End If

End Sub


'----------------------------------------------------------
'-- Purpose       : The procedures of a module, each with its header rubrics (Purpose to Returns)
'-- Prerequisites : none
'-- Invoked       : -
'-- Args          : moduleName - the module
'-- Returns       : a Collection, one entry per procedure
'----------------------------------------------------------
Private Function ListProceduresWithComments(ByVal moduleName As String) As Collection
    Dim codeMod As Object 'VBIDE.CodeModule
    Dim i As Long, procStart As Long, procLine As Long
    Dim lineText As String, procName As String
    Dim docBlock() As String
    Dim commentStart As Long, j As Long
    Dim procedureInfo As String

    Set ListProceduresWithComments = New Collection
    Set codeMod = ThisWorkbook.VBProject.VBComponents(moduleName).CodeModule

    With codeMod
        For i = 1 To .CountOfLines
            lineText = Trim(.Lines(i, 1))

            ' Detect the start of a procedure
            If lineText Like "Public *" Or lineText Like "Private *" Or _
               lineText Like "Friend *" Or lineText Like "Sub *" Or _
               lineText Like "Function *" Or lineText Like "Property *" Then

                procName = .ProcOfLine(i, clVBExt_pk_Proc)

                ' Look for the comments just above
                commentStart = i - 1
                Do While commentStart > 0 And Trim(.Lines(commentStart, 1)) Like "'*"
                    commentStart = commentStart - 1
                Loop

                ' Retrieve the comment block
                ReDim docBlock(0 To 4)
                For j = 0 To 4
                    docBlock(j) = ""
                Next j

                For j = commentStart + 1 To i - 1
                    lineText = Trim(.Lines(j, 1))
                    If InStr(lineText, "-- Purpose") > 0 Then
                        docBlock(0) = Trim(Mid(lineText, InStr(lineText, ":") + 1))
                    ElseIf InStr(lineText, "-- Prerequisites") > 0 Then
                        docBlock(1) = Trim(Mid(lineText, InStr(lineText, ":") + 1))
                    ElseIf InStr(lineText, "-- Invoked") > 0 Then
                        docBlock(2) = Trim(Mid(lineText, InStr(lineText, ":") + 1))
                    ElseIf InStr(lineText, "-- Args") > 0 Then
                        docBlock(3) = Trim(Mid(lineText, InStr(lineText, ":") + 1))
                    ElseIf InStr(lineText, "-- Returns") > 0 Then
                        docBlock(4) = Trim(Mid(lineText, InStr(lineText, ":") + 1))
                    End If
                Next j

                ' Output formatting
                procedureInfo = procName & " – " & docBlock(0)
                If docBlock(3) <> "" Then
                    procedureInfo = procedureInfo & " [Args: " & docBlock(3) & "]"
                End If

                ListProceduresWithComments.Add procedureInfo
            End If
        Next i
    End With
End Function


'----------------------------------------------------------
'-- Purpose       : The readable name of a procedure kind
'-- Prerequisites : none
'-- Invoked       : -
'-- Args          : procKind - the vbext_ProcKind value
'-- Returns       : the name
'----------------------------------------------------------
Private Function ProcedureTypeName(procKind As Object) As String ' VBIDE.vbext_ProcKind) As String
    Select Case procKind
        Case clVBExt_pk_Proc: ProcedureTypeName = "Procedure"
        Case clVBExt_pk_Let: ProcedureTypeName = "Property Let"
        Case clVBExt_pk_Set: ProcedureTypeName = "Property Set"
        Case clVBExt_pk_Get: ProcedureTypeName = "Property Get"
        Case Else: ProcedureTypeName = "Unknown"
    End Select
End Function


'----------------------------------------------------------
'-- Purpose       : Writes every string literal of the project, with its module, procedure and line,
'                   into a StringReport sheet of the active workbook
'-- Prerequisites : none
'-- Invoked       : -
'-- Args          : none
'----------------------------------------------------------
Sub ExtractStringLiteralsPerProcedure()

Dim vbProj As Object 'VBIDE.VBProject
Dim vbComp As Object 'VBIDE.VBComponent
Dim codeMod As Object 'VBIDE.CodeModule
Dim i As Long, j As Long
Dim procName As String
Dim procKind As Long 'VBIDE.vbext_ProcKind
Dim startLine As Long, numLines As Long
Dim lineText As String
Dim regex As Object, matches As Object, match As Object
Dim wsOutput As Worksheet
Dim rowOut As Long

    ' Creates a sheet for the results
    On Error Resume Next
    Set wsOutput = ActiveWorkbook.Worksheets("StringReport")
    If wsOutput Is Nothing Then
        Set wsOutput = ActiveWorkbook.Worksheets.Add
        wsOutput.Name = "StringReport"
    Else
        wsOutput.Cells.Clear
    End If
    On Error GoTo 0

    ' Headers
    wsOutput.Cells(1, 1).Value = "Module"
    wsOutput.Cells(1, 2).Value = "Procedure"
    wsOutput.Cells(1, 3).Value = "Line"
    wsOutput.Cells(1, 4).Value = "String"
    rowOut = 2

    ' Initialize a regex to capture the double-quoted strings
    Set regex = CreateObject("VBScript.RegExp")
    regex.Pattern = """[^""]*"""
    regex.Global = True
    regex.IgnoreCase = True

    Set vbProj = ThisWorkbook.VBProject

    For Each vbComp In vbProj.VBComponents

        If vbComp.Type = clVBExt_ct_StdModule Or _
           vbComp.Type = clVBExt_ct_ClassModule Or _
           vbComp.Type = clVBExt_ct_MSForm Then



        Set codeMod = vbComp.CodeModule
        Debug.Print vbComp.Name
        i = 1
        Do While i <= codeMod.CountOfLines
            procName = codeMod.ProcOfLine(i, procKind)

            If Len(procName) > 0 Then
                startLine = codeMod.ProcStartLine(procName, procKind)
                numLines = codeMod.ProcCountLines(procName, procKind)

                For j = startLine To startLine + numLines - 1
                    lineText = codeMod.Lines(j, 1)
                    If regex.Test(lineText) Then
                        Set matches = regex.Execute(lineText)
                        For Each match In matches
                            wsOutput.Cells(rowOut, 1).Value = vbComp.Name
                            wsOutput.Cells(rowOut, 2).Value = procName
                            wsOutput.Cells(rowOut, 3).Value = j
                            wsOutput.Cells(rowOut, 4).Value = match.Value
                            rowOut = rowOut + 1
                        Next
                    End If
                Next j

                i = startLine + numLines
            Else
                i = i + 1 ' Line outside any procedure
            End If
        Loop

        End If

    Next vbComp

    MsgBox "Extraction complete. " & rowOut - 2 & " strings found.", vbInformation

End Sub

#End If
