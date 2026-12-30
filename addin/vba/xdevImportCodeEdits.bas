Attribute VB_Name = "xdevImportCodeEdits"
'******************************************************************************
' MapeXlsm project - (c) B. Chevrier
' SPDX-License-Identifier: LicenseRef-MapeXlsm-1.1
' Licensed under the MapeXlsm License 1.1
' https://mapexlsm.fr/licence
' Third-party notices : see the NOTICE file
'******************************************************************************

'------------------------------------------------------------------------------
'
' Module name   : xdevImportCodeEdits
' Purpose       : Dev-only. Applies a file of text edits to the code modules of this project, through
'                 the VBE : each edit replaces a block of whole lines, found by its content, never by
'                 a line number. Every edit is first played in memory, in order : one block missing
'                 or found twice, and nothing is written.
' Depends on    : VBIDE trust access ; gpcDictionary
'
' File format   : cp1252 text, one edit after another :
'                   @@@ <module>             a block : the lines between <<< and === are replaced by the
'                   <<<                      lines between === and >>> (none : the block is deleted)
'                   ...before...
'                   ===
'                   ...after...
'                   >>>
'                   @@@ <module> RANGE       a range : the two lines between <<< and === are its first
'                                            and last lines, and everything between them goes too
'
'------------------------------------------------------------------------------


'--------------------------------------
' Methods
'--------------------------------------
' Public  ApplyCodeEdits            ([sFile])                               : plays the edits in memory, then applies them ; a report
' Private ReadEdits                 (sFile) As Collection                   : the edits of the file, each Array(module, range?, before(), after())
' Private ModuleLines               (sModule) As Variant                    : the lines of a code module, 0-based
' Private LocateEdit                (avLines, vEdit, lStart, lCount)        : the position of an edit's block ; raises unless found once
' Private EditedLines               (avLines, vEdit) As Variant             : the lines once the edit is applied
' Private ApplyToModule             (vEdit)                                 : applies one edit to its code module, in place
' Private LinesArray                (cLines) As Variant                     : a collection of lines as a 0-based array
' Private ReleaseMapsAndAppEvents   ()                                      : tears the add-in's live objects down
'--------------------------------------

Option Explicit

Private Const csDEFAULT_FILE        As String = "code_edits.txt"
Private Const csSTAGING_FOLDER      As String = "_tmp_src"
Private Const csMARK_EDIT           As String = "@@@ "
Private Const csMARK_BEFORE         As String = "<<<"
Private Const csMARK_AFTER          As String = "==="
Private Const csMARK_END            As String = ">>>"
Private Const csKIND_RANGE          As String = "RANGE"

'-- the slots of one edit
Private Const clEDIT_MODULE         As Long = 0
Private Const clEDIT_RANGE          As Long = 1
Private Const clEDIT_BEFORE         As Long = 2
Private Const clEDIT_AFTER          As Long = 3

'----------------------------------------------------------
'-- Purpose       : Applies the edits of a file to the code modules of this project
'-- Prerequisites : VBIDE trust access ; no map loaded
'-- Invoked       : by hand
'-- Args          : sFile - the edits file ; "" = code_edits.txt in _tmp_src, beside the add-in
'-- N.B           : edits are applied in place, block by block : the hidden attribute lines of the
'                   procedures are never rewritten. Export the sources afterwards
'----------------------------------------------------------
Public Sub ApplyCodeEdits(Optional ByVal sFile As String = "")

    On Error GoTo ErrH:

Dim oSimulated  As gpcDictionary
Dim cEdits      As Collection
Dim vEdit       As Variant
Dim vModule     As Variant
Dim sModules    As String

    If Len(sFile) = 0 Then sFile = ThisWorkbook.Path & Application.PathSeparator & csSTAGING_FOLDER & _
                                   Application.PathSeparator & csDEFAULT_FILE
    Set cEdits = ReadEdits(sFile)

'---- pass 1 : every edit played in memory, in order ; a failure raises before anything is written
    Set oSimulated = New gpcDictionary
    For Each vEdit In cEdits
        If Not oSimulated.Exists(vEdit(clEDIT_MODULE)) Then _
            oSimulated.Add vEdit(clEDIT_MODULE), ModuleLines(CStr(vEdit(clEDIT_MODULE)))
        oSimulated.Item(vEdit(clEDIT_MODULE)) = EditedLines(oSimulated.Item(vEdit(clEDIT_MODULE)), vEdit)
    Next vEdit

'---- The live objects go before their classes are rewritten
    ReleaseMapsAndAppEvents

'---- pass 2 : the same edits on the code modules
    For Each vEdit In cEdits
        ApplyToModule vEdit
    Next vEdit

    For Each vModule In oSimulated.Keys
        sModules = sModules & vbCrLf & "  " & CStr(vModule)
    Next vModule
    MsgBox cEdits.Count & " edits applied, in :" & sModules & vbCrLf & vbCrLf & "Export the sources now.", _
           vbInformation, "xdevImportCodeEdits"

    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "xdevImportCodeEdits.ApplyCodeEdits", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Tears down the add-in's live objects (events sink, model, libraries)
'-- Prerequisites : none
'-- Invoked       : Me>ApplyCodeEdits
'-- Args          : none
'-- N.B           : rewriting the class of a live object resets the project without any teardown, and Excel can
'                   then no longer quit
'-- N.B           : nothing recreates them : the add-in stays inert until xdevUtils>ResetMapsAndAppEvents, or
'                   until Excel is opened again
'----------------------------------------------------------
Private Sub ReleaseMapsAndAppEvents()

    On Error GoTo ErrH:

    Set ThisWorkbook.AppEvtMngr = Nothing
    If Not ThisWorkbook.Maps Is Nothing Then
        ThisWorkbook.Maps.ShutDown
        Set ThisWorkbook.Maps = Nothing
    End If

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "xdevImportCodeEdits.ReleaseMapsAndAppEvents", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Reads the edits of a file
'-- Prerequisites : none
'-- Invoked       : Me>ApplyCodeEdits
'-- Args          : sFile - the edits file
'-- Returns       : a collection of Array(module, range?, before lines, after lines)
'-- N.B           : a marker out of place raises, with its line number in the file
'----------------------------------------------------------
Private Function ReadEdits(ByVal sFile As String) As Collection

    On Error GoTo ErrH:

Dim cBefore     As Collection
Dim cAfter      As Collection
Dim iFile       As Integer
Dim lLine       As Long
Dim lState      As Long         ' 0 between edits, 1 header read, 2 in before, 3 in after
Dim sLine       As String
Dim sModule     As String
Dim bRange      As Boolean

    If Len(Dir$(sFile)) = 0 Then Err.Raise vbObjectError + 980, "xdevImportCodeEdits.ReadEdits", _
        "Edits file not found : " & sFile

    Set ReadEdits = New Collection
    iFile = FreeFile
    Open sFile For Input As #iFile
    Do While Not EOF(iFile)
        Line Input #iFile, sLine
        lLine = lLine + 1
        Select Case lState
            Case 0
                If Left$(sLine, Len(csMARK_EDIT)) = csMARK_EDIT Then
                    sModule = Trim$(Mid$(sLine, Len(csMARK_EDIT) + 1))
                    bRange = (UCase$(Right$(sModule, Len(csKIND_RANGE) + 1)) = " " & csKIND_RANGE)
                    If bRange Then sModule = Trim$(Left$(sModule, Len(sModule) - Len(csKIND_RANGE)))
                    lState = 1
                ElseIf Len(Trim$(sLine)) > 0 Then
                    Err.Raise vbObjectError + 981, "xdevImportCodeEdits.ReadEdits", _
                        "Line " & lLine & " : text outside an edit."
                End If
            Case 1
                If sLine <> csMARK_BEFORE Then Err.Raise vbObjectError + 981, "xdevImportCodeEdits.ReadEdits", _
                    "Line " & lLine & " : " & csMARK_BEFORE & " expected."
                Set cBefore = New Collection
                lState = 2
            Case 2
                If sLine = csMARK_AFTER Then
                    Set cAfter = New Collection
                    lState = 3
                Else
                    cBefore.Add sLine
                End If
            Case 3
                If sLine = csMARK_END Then
                    If cBefore.Count = 0 Or (bRange And cBefore.Count <> 2) Then _
                        Err.Raise vbObjectError + 981, "xdevImportCodeEdits.ReadEdits", _
                            "Line " & lLine & " : the edit of " & sModule & " has no block, or a range without its two lines."
                    ReadEdits.Add Array(sModule, bRange, LinesArray(cBefore), LinesArray(cAfter))
                    lState = 0
                Else
                    cAfter.Add sLine
                End If
        End Select
    Loop
    Close #iFile
    iFile = 0

    If lState <> 0 Then Err.Raise vbObjectError + 981, "xdevImportCodeEdits.ReadEdits", _
        "The file ends inside an edit of " & sModule & "."

    Exit Function

ErrH:
    Dim lErrN As Long, sErrSrc As String, sErrDesc As String, lErrLine As Long
    lErrN = Err.Number
    sErrSrc = Err.Source
    sErrDesc = Err.Description
    lErrLine = Erl
    If iFile <> 0 Then Close #iFile
    fmodErrors_RaiseError lErrN, sErrSrc, "xdevImportCodeEdits.ReadEdits", sErrDesc, lErrLine

End Function

'----------------------------------------------------------
'-- Purpose       : The lines of a code module
'-- Prerequisites : VBIDE trust access
'-- Invoked       : Me>ApplyCodeEdits, >ApplyToModule
'-- Args          : sModule - the component name
'-- Returns       : a 0-based array of the lines ; an empty array for an empty module
'----------------------------------------------------------
Private Function ModuleLines(ByVal sModule As String) As Variant

    On Error GoTo ErrH:

Dim oComponent  As Object
Dim lCount      As Long

    On Error Resume Next
    Set oComponent = ThisWorkbook.VBProject.VBComponents(sModule)
    On Error GoTo ErrH:
    If oComponent Is Nothing Then Err.Raise vbObjectError + 982, "xdevImportCodeEdits.ModuleLines", _
        "No component " & sModule & " in this project."

    lCount = oComponent.CodeModule.CountOfLines
    If lCount = 0 Then
        ModuleLines = Split(vbNullString, vbCrLf)
    Else
        ModuleLines = Split(oComponent.CodeModule.Lines(1, lCount), vbCrLf)
    End If

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "xdevImportCodeEdits.ModuleLines", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Locates the block of an edit among the lines of its module
'-- Prerequisites : none
'-- Invoked       : Me>EditedLines, >ApplyToModule
'-- Args          : avLines - the module lines, 0-based
'                   vEdit   - the edit
'                   lStart  - [out] the first line of the block, 0-based
'                   lCount  - [out] the number of lines of the block
'-- N.B           : a block must occur exactly once, as consecutive whole lines ; a range needs its
'                   first line once, and ends on the first occurrence of its last line after it
'----------------------------------------------------------
Private Sub LocateEdit(ByVal avLines As Variant, ByVal vEdit As Variant, ByRef lStart As Long, ByRef lCount As Long)

    On Error GoTo ErrH:

Dim avBefore    As Variant
Dim lHits       As Long
Dim lLine       As Long
Dim lInner      As Long
Dim bSame       As Boolean

    avBefore = vEdit(clEDIT_BEFORE)
    lStart = -1

    If vEdit(clEDIT_RANGE) Then
        For lLine = 0 To UBound(avLines)
            If avLines(lLine) = avBefore(0) Then
                lHits = lHits + 1
                lStart = lLine
            End If
        Next lLine
        If lHits <> 1 Then Err.Raise vbObjectError + 983, "xdevImportCodeEdits.LocateEdit", _
            vEdit(clEDIT_MODULE) & " : the first line of the range is found " & lHits & " times : " & avBefore(0)
        For lLine = lStart To UBound(avLines)
            If avLines(lLine) = avBefore(1) Then
                lCount = lLine - lStart + 1
                Exit Sub
            End If
        Next lLine
        Err.Raise vbObjectError + 983, "xdevImportCodeEdits.LocateEdit", _
            vEdit(clEDIT_MODULE) & " : the last line of the range is not found after its first : " & avBefore(1)
    End If

    lCount = UBound(avBefore) + 1
    For lLine = 0 To UBound(avLines) - lCount + 1
        bSame = True
        For lInner = 0 To lCount - 1
            If avLines(lLine + lInner) <> avBefore(lInner) Then
                bSame = False
                Exit For
            End If
        Next lInner
        If bSame Then
            lHits = lHits + 1
            lStart = lLine
        End If
    Next lLine
    If lHits <> 1 Then Err.Raise vbObjectError + 983, "xdevImportCodeEdits.LocateEdit", _
        vEdit(clEDIT_MODULE) & " : the block is found " & lHits & " times : " & avBefore(0)

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "xdevImportCodeEdits.LocateEdit", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : The lines of a module once an edit is applied, in memory
'-- Prerequisites : none
'-- Invoked       : Me>ApplyCodeEdits
'-- Args          : avLines - the module lines, 0-based ; vEdit - the edit
'-- Returns       : the new lines, 0-based
'----------------------------------------------------------
Private Function EditedLines(ByVal avLines As Variant, ByVal vEdit As Variant) As Variant

    On Error GoTo ErrH:

Dim cOut    As Collection
Dim vLine   As Variant
Dim lStart  As Long
Dim lCount  As Long
Dim lLine   As Long

    LocateEdit avLines, vEdit, lStart, lCount

    Set cOut = New Collection
    For lLine = 0 To lStart - 1
        cOut.Add avLines(lLine)
    Next lLine
    For Each vLine In vEdit(clEDIT_AFTER)
        cOut.Add vLine
    Next vLine
    For lLine = lStart + lCount To UBound(avLines)
        cOut.Add avLines(lLine)
    Next lLine
    EditedLines = LinesArray(cOut)

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "xdevImportCodeEdits.EditedLines", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Applies one edit to its code module, in place
'-- Prerequisites : VBIDE trust access
'-- Invoked       : Me>ApplyCodeEdits
'-- Args          : vEdit - the edit
'-- N.B           : located again on the live module : an earlier edit may have moved its lines
'----------------------------------------------------------
Private Sub ApplyToModule(ByVal vEdit As Variant)

    On Error GoTo ErrH:

Dim oCodeModule As Object
Dim lStart      As Long
Dim lCount      As Long

    LocateEdit ModuleLines(CStr(vEdit(clEDIT_MODULE))), vEdit, lStart, lCount

    Set oCodeModule = ThisWorkbook.VBProject.VBComponents(CStr(vEdit(clEDIT_MODULE))).CodeModule
    oCodeModule.DeleteLines lStart + 1, lCount
    If UBound(vEdit(clEDIT_AFTER)) >= 0 Then oCodeModule.InsertLines lStart + 1, Join(vEdit(clEDIT_AFTER), vbCrLf)

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "xdevImportCodeEdits.ApplyToModule", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : A collection of lines as an array
'-- Prerequisites : none
'-- Invoked       : Me>ReadEdits, >EditedLines
'-- Args          : cLines - the lines
'-- Returns       : a 0-based String array ; an empty array (UBound -1) for no line
'----------------------------------------------------------
Private Function LinesArray(ByVal cLines As Collection) As Variant

    On Error GoTo ErrH:

Dim asLines()   As String
Dim lLine       As Long

    If cLines.Count = 0 Then
        LinesArray = Split(vbNullString, vbCrLf)
        Exit Function
    End If
    ReDim asLines(0 To cLines.Count - 1)
    For lLine = 1 To cLines.Count
        asLines(lLine - 1) = cLines(lLine)
    Next lLine
    LinesArray = asLines

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "xdevImportCodeEdits.LinesArray", Err.Description, Erl

End Function

