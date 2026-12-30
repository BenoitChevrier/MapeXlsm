Attribute VB_Name = "xdevDocFunctions"
'******************************************************************************
' MapeXlsm project - (c) B. Chevrier
' SPDX-License-Identifier: LicenseRef-MapeXlsm-1.1
' Licensed under the MapeXlsm License 1.1
' https://mapexlsm.fr/licence
' Third-party notices : see the NOTICE file
'******************************************************************************

'------------------------------------------------------------------------------
'
' Module name   : xdevDocFunctions
' Purpose       : dev-only documentation engine (xdev* : excluded from the distributed
'                 .xlam by BuildAddin). Reads this workbook's VBA project through the VBE
'                 - late binding, no MS VBA Extensibility reference - to enumerate modules,
'                 procedures and public enums with their header comments and section
'                 context ; parses '@<tag>-tagged narrative sections ; resolves a cited
'                 reference (procedure / enum / member) for the double-click "go to
'                 reference". Owns the dev-doc window launcher and its ribbon onAction.
'                 Windows only : the VBIDE object model does not exist on Mac.
' Depends on    : xdevUfDocumentation, fmodErrors. Needs "Trust access to the VBA project object
'
'------------------------------------------------------------------------------


'--------------------------------------
' Methods
'--------------------------------------
' Public  ShowDevDocumentation      ()                                                     : opens the dev-doc window (guards VBA-project trust access)
' Public  RCbShowDevDocumentation   (control As IRibbonControl)                            : dev-doc button onAction (kept here so the dist .xlam has no dangling call)
' Public  DevDocEngineLoaded        () As Boolean                                          : presence marker probed by the ribbon getVisible (dev build only)
' Public  ParseDocSections          (sTagLetter, sProjName, sModuleName) As Collection     : '@<tag>-tagged sections -> Array(title, content)
' Public  ListCodeModules           (sProjName) As Collection                              : std / class / form module names, alphabetical
' Public  ListProceduresWithHeaders (sModuleName, sProjName) As Collection                 : Array(display, header, L1, L2, L3) per procedure
' Public  ListEnumsWithSections     (sModuleName, sProjName) As Collection                 : Array(name, header+block, L1, L2, L3) per Public Enum
' Public  ClassHierarchyPath        (sModuleName, sProjName, bClassified, sNote) As Variant: "Hierarchy :" header path as segments
' Public  DocFamilyOf               (sName) As String                                      : Reference-tree family label from a name prefix
' Public  ResolveProcRef            (sToken, sProjName) As Variant                         : "Q.Method" / "mod>Proc" / "Proc" -> Array(module, proc)
' Public  ResolveProcDisplay        (sModuleName, sProcName, sProjName) As String          : bare proc name -> display name ([Get]/[Let]/[Set])
' Public  ResolveEnumRef            (sToken, sProjName) As Variant                         : enum name / member -> Array(module, enumName)
' Public  GetProcedureBody          (sModuleName, sDisplay, sProjName) As String           : procedure body source
' Public  GetProcedureHeader        (sModuleName, sDisplay, sProjName) As String           : procedure header comment block
' Public  IsProperty                (sDisplay) As Boolean                                  : True if a display name denotes a property
' Public  StripKindPrefix           (sDisplay) As String                                   : removes a leading "[Get] " / "[Let] " / "[Set] "
' Public  GoToProcedureInIDE        (sModuleName, sDisplay, sProjName) As Boolean          : opens the VBE on a procedure's declaration line
' Public  GoToEnumInIDE             (sModuleName, sEnumName, sProjName) As Boolean         : opens the VBE on an enum's Public Enum line
' Public  GoToDocSectionInIDE       (sTagLetter, sModule, lIndex, sProjName) As Boolean    : opens the VBE on the Nth '@<tag># section line
' Public  GoToModuleInIDE           (sModuleName, sProjName) As Boolean                    : opens the VBE on a module's first line
' Private ResolveProject            (sProjName) As Object                                  : the VBProject ("" = active)
' Private ResolveCodeModule         (sProjName, sModuleName) As Object                     : a component's CodeModule
' Private ShowCodePaneAt            (oCodeMod, lCaretLine, lTopLine) As Boolean            : shows the VBE, scrolls a code pane, puts the caret
' Private ProcInModule              (oProj, sModuleName, sMethod) As Boolean               : proc exists in the module under any kind
' Private ProcHasKind               (oCodeMod, sProcName, lKind) As Boolean                : proc really exists with that kind (ProcOfLine-confirmed)
' Private ProcKindPrefix            (lKind) As String                                      : "[Get] " / "[Let] " / "[Set] " / "" for a kind
' Private GetProcKindFromDisplay    (sDisplay) As Long                                     : proc kind encoded by a display prefix
' Private FindCommentStart          (sLine, bIsRem) As Long                                : comment-marker position outside strings, else 0
' Private IsRemKeyword              (sLine, i) As Boolean                                  : True if "Rem" at i is an isolated token
' Private ScanSectionsInRange       (oCodeMod, lFromLine, lToLine, curL1, curL2, curL3)    : applies dash-bar dividers to L1 / L2 / L3
' Private CommentText               (sInput) As String                                     : comment text (leading apostrophe removed)
' Private DashBarLen                (sInput) As Long                                       : dash count of a pure dash-bar line, else 0
' Private ApostropheBarLen          (sInput) As Long                                       : apostrophe count of a pure apostrophe line (unused twin)
' Private IsSectionDividerLine      (oCodeMod, i) As Boolean                               : line belongs to a section divider
' Private IsFlankedName             (oCodeMod, i) As Boolean                               : comment name flanked above & below by dash-bars
' Private EnumOfTokenInModule       (oCodeMod, sToken) As String                           : enum name if token is that enum or a member
' Private MemberNameOfLine          (sLine) As String                                      : member identifier of an enum body line
'--------------------------------------

Option Explicit

'----- Module constants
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

'----- Box-drawing / emphasis code points (rendered at display time)
Private Const clBOX_TEE                 As Long = 9500
Private Const clBOX_DASH                As Long = 9472
Private Const clBOX_ELL                 As Long = 9492
Private Const clBOX_PIPE                As Long = 9474
Private Const clBOX_PLAY                As Long = 9654
Private Const clEMPH_OPEN               As Long = 9658
Private Const clEMPH_CLOSE              As Long = 9668


'----------------------------------------------------------
' Public Methods
'----------------------------------------------------------

'------------------------------
' Documentation windows
'------------------------------

'----------------------------------------------------------
'-- Purpose       : Opens the developer documentation, but only if VBA-project access is
'                   granted (the Reference view reads the project through the VBE).
'-- Prerequisites : "Trust access to the VBA project object model" (Trust Center).
'-- Invoked       : Me>RCbShowDevDocumentation
'----------------------------------------------------------
Public Sub ShowDevDocumentation()

Dim bTrusted As Boolean
Dim lCount   As Long

    On Error Resume Next
    lCount = Application.VBE.ActiveVBProject.VBComponents.Count   ' raises 1004 if not trusted
    bTrusted = (Err.Number = 0)
    On Error GoTo 0

    If Not bTrusted Then
        MsgBox "The developer documentation reads this workbook's VBA project, " & _
               "which requires access to be granted." & vbCrLf & vbCrLf & _
               "Enable it, then reopen : File > Options > Trust Center > " & _
               "Trust Center Settings > Macro Settings > tick " & _
               "'Trust access to the VBA project object model'.", _
               vbExclamation, "Developer documentation"
        Exit Sub
    End If
    xdevUfDocumentation.Show

End Sub

' Callbacks for ShowdDevDocumentation button in built-in ribbon 'dev' tab
Public Sub RCbShowDevDocumentation(control As IRibbonControl)
    xdevDocFunctions.ShowDevDocumentation
End Sub

'----------------------------------------------------------
'-- Purpose       : Presence marker for the ShowdDevDocumentation button getVisible probe.
'                   Exists only in the dev build (this module is xdev*, excluded from the distributed .xlam),
'                   so a successful late-bound Application.Run of it means "dev build".
'-- Prerequisites : none
'-- Invoked       : mmodCustomRibbon>RCbShowDevDocumentationGetVisible (via Application.Run)
'-- Returns       : always True
'----------------------------------------------------------
Public Function DevDocEngineLoaded() As Boolean
    DevDocEngineLoaded = True
End Function


'------------------------------
' Content parsing (@-tagged sections)
'------------------------------

'----------------------------------------------------------
'-- Purpose       : Parses '@-tagged doc sections of a module into (title, content) pairs.
'                   Stream selected by tag letter : "@<tag>#<title>" opens a section,
'                   "@<tag><line>" adds content, "@<tag>" alone = paragraph break.
'                   tag="" reads the legacy bare "@#" / "@" format (arrows "@>" included).
'-- Prerequisites : VBIDE trust access ; module holds '@<tag>-tagged comments.
'-- Invoked       : xdevUfDocumentation>BuildConceptionTree, >LoadSections
'-- Args          : sTagLetter  - stream selector ("" | "u" | "d" | "w" | "o")
'                   sProjName   - VBProject name ("" = active project)
'                   sModuleName - component holding the tagged comments
'-- Returns       : Collection of Array(title, content)
'----------------------------------------------------------
Public Function ParseDocSections( _
        Optional ByVal sTagLetter As String = "", _
        Optional ByVal sProjName As String = "", _
        Optional ByVal sModuleName As String = "Documentation") As Collection

Dim oResult       As New Collection
Dim oCodeMod      As Object 'VBIDE.CodeModule
Dim sTag          As String, lTagLen As Long
Dim i             As Long, sLine As String
Dim lCommentStart As Long, bIsRem As Boolean
Dim sBody         As String, sPayload As String
Dim sTitle        As String, sContent As String
Dim bHasSection   As Boolean

    If sProjName = "" Then
        Set oCodeMod = Application.VBE.ActiveVBProject.VBComponents(sModuleName).CodeModule
    Else
        Set oCodeMod = Application.VBE.VBProjects(sProjName).VBComponents(sModuleName).CodeModule
    End If

    sTag = "@" & sTagLetter          ' "@d", "@w", ... ; "@" when untagged (legacy)
    lTagLen = Len(sTag)

    sTitle = ""
    sContent = ""
    bHasSection = False

    For i = 1 To oCodeMod.CountOfLines
        sLine = oCodeMod.Lines(i, 1)
        lCommentStart = FindCommentStart(sLine, bIsRem)
        If lCommentStart = 0 Then GoTo NextLine

        ' Comment text, marker (' or Rem) removed
        sBody = Trim$(Mid$(sLine, lCommentStart + IIf(bIsRem, 3, 1)))

        If Left$(sBody, lTagLen + 1) = sTag & "#" Then
            ' New section title : close the previous one
            If bHasSection Then oResult.Add Array(sTitle, RTrim$(sContent))
            sTitle = Trim$(Mid$(sBody, lTagLen + 2))
            sContent = ""
            bHasSection = True

        ElseIf Left$(sBody, lTagLen) = sTag Then
            ' Content line for this tag ("@<tag>" alone = paragraph break)
            sPayload = Mid$(sBody, lTagLen + 1)
            If Left$(sPayload, 1) = " " Then sPayload = Mid$(sPayload, 2)
            If Len(Trim$(sPayload)) = 0 Then
                sContent = sContent & vbCrLf
            Else
                sContent = sContent & sPayload & vbCrLf
            End If
        End If
NextLine:
    Next i

    ' Close the last section
    If bHasSection Then oResult.Add Array(sTitle, RTrim$(sContent))

    Set ParseDocSections = oResult

End Function


'------------------------------
' Module & member enumeration
'------------------------------

'----------------------------------------------------------
'-- Purpose       : Std + class + form module names of a project, alphabetical.
'-- Prerequisites : VBIDE trust access.
'-- Invoked       : xdevUfDocumentation>BuildReferenceTree
'-- Args          : sProjName - VBProject name ("" = active project)
'-- Returns       : Collection of module-name strings
'----------------------------------------------------------
Public Function ListCodeModules(Optional ByVal sProjName As String = "") As Collection

Dim oProj    As Object 'VBIDE.VBProject
Dim oComp    As Object 'VBIDE.VBComponent
Dim oResult  As New Collection
Dim i        As Long, j As Long, sTmp As String
Dim asNames() As String
Dim lN       As Long

    Set oProj = ResolveProject(sProjName)

    lN = 0
    ReDim asNames(0 To oProj.VBComponents.Count - 1)
    For Each oComp In oProj.VBComponents
        If oComp.Type = clVBExt_ct_StdModule Or oComp.Type = clVBExt_ct_ClassModule _
          Or oComp.Type = clVBExt_ct_MSForm Then
           asNames(lN) = oComp.Name: lN = lN + 1
        End If
    Next

    If lN = 0 Then Set ListCodeModules = oResult: Exit Function
    ReDim Preserve asNames(0 To lN - 1)

    ' insertion sort, case-insensitive
    For i = 1 To lN - 1
        sTmp = asNames(i): j = i - 1
        Do While j >= 0
            If StrComp(asNames(j), sTmp, vbTextCompare) <= 0 Then Exit Do
            asNames(j + 1) = asNames(j): j = j - 1
        Loop
        asNames(j + 1) = sTmp
    Next
    For i = 0 To lN - 1: oResult.Add asNames(i): Next

    Set ListCodeModules = oResult

End Function

'----------------------------------------------------------
'-- Purpose       : Every procedure of a module with its leading header comment block.
'                   Walks procedures canonically (handles Sub / Function / Property
'                   Get / Let / Set), so variable declarations are never mistaken for
'                   procedures. Also reports the section context (L1 / L2 / L3).
'-- Prerequisites : VBIDE trust access.
'-- Invoked       : xdevUfDocumentation>EnsureLoaded
'-- Args          : sModuleName - component name ; sProjName - "" = active project
'-- Returns       : Collection of Array(display, headerText, L1, L2, L3)
'----------------------------------------------------------
Public Function ListProceduresWithHeaders( _
        ByVal sModuleName As String, _
        Optional ByVal sProjName As String = "") As Collection

Dim oCodeMod As Object 'VBIDE.CodeModule
Dim lKind    As Long   'VBIDE.vbext_ProcKind
Dim oResult  As New Collection
Dim i        As Long, sName As String
Dim lStart   As Long, lBody As Long, lCount As Long
Dim sHeader  As String, j As Long, sLine As String
Dim curL1    As String, curL2 As String, curL3 As String

    Set oCodeMod = ResolveCodeModule(sProjName, sModuleName)

    i = oCodeMod.CountOfDeclarationLines + 1
    Do While i <= oCodeMod.CountOfLines
        sName = oCodeMod.ProcOfLine(i, lKind)
        If sName = "" Then
            i = i + 1
        Else
            lStart = oCodeMod.ProcStartLine(sName, lKind)
            lBody = oCodeMod.ProcBodyLine(sName, lKind)
            lCount = oCodeMod.ProcCountLines(sName, lKind)

            ScanSectionsInRange oCodeMod, lStart, lBody - 1, curL1, curL2, curL3

            sHeader = ""
            For j = lStart To lBody - 1                 ' header = comment lines above the body (section dividers excluded)
                sLine = oCodeMod.Lines(j, 1)
                If Trim$(sLine) Like "'*" Then
                    If Not IsSectionDividerLine(oCodeMod, j) Then sHeader = sHeader & Mid$(LTrim$(sLine), 2) & vbCrLf
                End If
            Next j

            oResult.Add Array(ProcKindPrefix(lKind) & sName, RTrim$(sHeader), curL1, curL2, curL3)
            i = lStart + lCount                          ' jump past the whole proc region
        End If
    Loop
    Set ListProceduresWithHeaders = oResult

End Function

'----------------------------------------------------------
'-- Purpose       : Public Enum blocks of a module, each with its leading comment block
'                   and its section context (like ListProceduresWithHeaders).
'-- Prerequisites : VBIDE trust access.
'-- Invoked       : xdevUfDocumentation>EnsureLoaded
'-- Args          : sModuleName - component name ; sProjName - "" = active project
'-- Returns       : Collection of Array(enumName, headerAndBlock, L1, L2, L3)
'----------------------------------------------------------
Public Function ListEnumsWithSections( _
        ByVal sModuleName As String, _
        Optional ByVal sProjName As String = "") As Collection

Dim oResult    As New Collection
Dim oCodeMod   As Object 'VBIDE.CodeModule
Dim i          As Long, sLine As String, sName As String, lQuote As Long
Dim curL1      As String, curL2 As String, curL3 As String
Dim lScannedTo As Long
Dim h          As Long, sHLine As String
Dim lFirst     As Long, lLast As Long, sHdr As String, hh As Long
Dim j          As Long, sBlk As String
Dim sOutBody   As String

    Set oCodeMod = ResolveCodeModule(sProjName, sModuleName)
    lScannedTo = 0

    i = 1
    Do While i <= oCodeMod.CountOfLines
        sLine = Trim$(oCodeMod.Lines(i, 1))
        If LCase$(Left$(sLine, 12)) = "public enum " Then
            ScanSectionsInRange oCodeMod, lScannedTo + 1, i - 1, curL1, curL2, curL3
            sName = Trim$(Mid$(sLine, 13))
            lQuote = InStr(sName, "'"): If lQuote > 0 Then sName = Trim$(Left$(sName, lQuote - 1))

            ' -- leading comment block : walk up over comments / blanks ; stop at code or a pure dash-bar
            h = i - 1
            Do While h >= 1
                sHLine = oCodeMod.Lines(h, 1)
                If Trim$(sHLine) = "" Then
                    ' blank inside the block : keep walking
                ElseIf Left$(Trim$(sHLine), 1) = "'" And DashBarLen(sHLine) = 0 Then
                    ' plain comment : part of the header
                Else
                    Exit Do            ' code line or dash-bar : boundary
                End If
                h = h - 1
            Loop
            lFirst = h + 1: lLast = i - 1
            Do While lFirst <= lLast: If Trim$(oCodeMod.Lines(lFirst, 1)) <> "" Then Exit Do Else lFirst = lFirst + 1
            Loop
            Do While lLast >= lFirst: If Trim$(oCodeMod.Lines(lLast, 1)) <> "" Then Exit Do Else lLast = lLast - 1
            Loop
            sHdr = ""
            For hh = lFirst To lLast: sHdr = sHdr & oCodeMod.Lines(hh, 1) & vbCrLf: Next

            ' -- enum block : Public Enum ... End Enum
            sBlk = oCodeMod.Lines(i, 1) & vbCrLf
            j = i + 1
            Do While j <= oCodeMod.CountOfLines
                sBlk = sBlk & oCodeMod.Lines(j, 1) & vbCrLf
                If LCase$(Trim$(oCodeMod.Lines(j, 1))) = "end enum" Then Exit Do
                j = j + 1
            Loop

            If Len(sHdr) > 0 Then sOutBody = sHdr & vbCrLf & RTrim$(sBlk) Else sOutBody = RTrim$(sBlk)
            oResult.Add Array(sName, sOutBody, curL1, curL2, curL3)
            lScannedTo = j: i = j + 1
        Else
            i = i + 1
        End If
    Loop
    Set ListEnumsWithSections = oResult

End Function

'----------------------------------------------------------
'-- Purpose       : Hierarchy path of a class from its "Hierarchy :" header line, as
'                   segments (Empty if "None"). Collapses consecutive duplicate segments.
'                   Strips a trailing "[classified: <note>]" tag and reports it through
'                   bClassified / sClassifyNote.
'-- Prerequisites : VBIDE trust access.
'-- Invoked       : xdevUfDocumentation>BuildReferenceTree, >OwnerNodeKey
'-- Args          : sModuleName   - class name ; sProjName - "" = active project
'                   bClassified   - [out] True if a "[classified]" tag was found
'                   sClassifyNote - [out] the tag note, if any
'-- Returns       : 0-based String array of path segments, or Empty
'----------------------------------------------------------
Public Function ClassHierarchyPath( _
        ByVal sModuleName As String, _
        Optional ByVal sProjName As String = "", _
        Optional ByRef bClassified As Boolean, _
        Optional ByRef sClassifyNote As String) As Variant

Dim oCodeMod As Object 'VBIDE.CodeModule
Dim lMaxLine As Long, i As Long, lColon As Long, lBracket As Long, lNoteColon As Long, lNoteEnd As Long
Dim sLine    As String, sRest As String, sTag As String
Dim asParts() As String
Dim asOut()  As String, lN As Long, k As Long, sSeg As String, sPrev As String

    bClassified = False
    sClassifyNote = ""
    Set oCodeMod = ResolveCodeModule(sProjName, sModuleName)
    lMaxLine = oCodeMod.CountOfDeclarationLines

    If lMaxLine > 60 Then lMaxLine = 60

    For i = 1 To lMaxLine
        sLine = oCodeMod.Lines(i, 1)
        If Left$(Trim$(sLine), 1) = "'" And InStr(sLine, "Hierarchy") > 0 Then
            lColon = InStr(sLine, ":")
            If lColon = 0 Then Exit Function
            sRest = Trim$(Mid$(sLine, lColon + 1))
            lBracket = InStr(sRest, "[")
            If lBracket > 0 Then
                sTag = Mid$(sRest, lBracket)
                If InStr(LCase$(sTag), "classif") > 0 Then
                    bClassified = True
                    lNoteColon = InStr(sTag, ":"): lNoteEnd = InStr(sTag, "]")
                    If lNoteColon > 0 And lNoteEnd > lNoteColon Then sClassifyNote = Trim$(Mid$(sTag, lNoteColon + 1, lNoteEnd - lNoteColon - 1))
                End If
                sRest = Trim$(Left$(sRest, lBracket - 1))
            End If
            If Len(sRest) = 0 Or LCase$(Left$(sRest, 4)) = "none" Then Exit Function
            asParts = Split(sRest, ">")
            ReDim asOut(0 To UBound(asParts)): lN = 0: sPrev = ""
            For k = 0 To UBound(asParts)
                sSeg = Trim$(asParts(k))
                If Len(sSeg) > 0 And sSeg <> sPrev Then asOut(lN) = sSeg: lN = lN + 1: sPrev = sSeg
            Next
            If lN > 0 Then ReDim Preserve asOut(0 To lN - 1): ClassHierarchyPath = asOut
            Exit Function
        End If
    Next

End Function

'----------------------------------------------------------
'-- Purpose       : Family label of a module / class / form, by name prefix
'                   (Reference-tree grouping).
'-- Prerequisites : none
'-- Invoked       : xdevUfDocumentation>BuildReferenceTree, >OwnerNodeKey
'-- Args          : sName - the component name
'-- Returns       : the family label
'----------------------------------------------------------
Public Function DocFamilyOf(ByVal sName As String) As String

Dim sLower As String

    sLower = LCase$(sName)
    Select Case True
        Case sLower Like "gpc*":  DocFamilyOf = "Generic containers"
        Case sLower Like "fmod*": DocFamilyOf = "Functional modules"
        Case sLower Like "mmod*": DocFamilyOf = "UI - ribbon / menus"
        Case sLower Like "uf*":   DocFamilyOf = "Forms"
        Case sLower Like "mx*":   DocFamilyOf = "Map model"
        Case sLower Like "xdev*": DocFamilyOf = "Development"
        Case sLower Like "Doc*":  DocFamilyOf = "Documentation"
        Case Else:                DocFamilyOf = "Other"
    End Select

End Function


'------------------------------
' Reference resolvers
'------------------------------

'----------------------------------------------------------
'-- Purpose       : Resolves a cited reference ("Prop.Method", "module>Proc", "Proc") to
'                   (module, proc). Tries the qualifier, then "mx"&qualifier, then a global
'                   scan.
'-- Prerequisites : VBIDE trust access.
'-- Invoked       : xdevUfDocumentation>txtContent_DblClick
'-- Args          : sToken    - the cited reference
'                   sProjName - "" = active project
'-- Returns       : Array(moduleName, procName), or Empty if unresolved
'----------------------------------------------------------
Public Function ResolveProcRef( _
        ByVal sToken As String, _
        Optional ByVal sProjName As String = "") As Variant

Dim oProj      As Object 'VBIDE.VBProject
Dim oComp      As Object 'VBIDE.VBComponent
Dim i          As Long, sChar As String, lPos As Long
Dim sQualifier As String, sMethod As String

    Set oProj = ResolveProject(sProjName)

    lPos = 0
    For i = Len(sToken) To 1 Step -1               ' split on last '.' or '>'
        sChar = Mid$(sToken, i, 1)
        If sChar = "." Or sChar = ">" Then lPos = i: Exit For
    Next

    If lPos > 0 Then
        sQualifier = Left$(sToken, lPos - 1)
        sMethod = Mid$(sToken, lPos + 1)
        For i = Len(sQualifier) To 1 Step -1       ' keep only the qualifier's last segment
            sChar = Mid$(sQualifier, i, 1)
            If sChar = "." Or sChar = ">" Then sQualifier = Mid$(sQualifier, i + 1): Exit For
        Next
    Else
        sMethod = sToken
    End If
    If Len(sMethod) = 0 Then Exit Function

    If Len(sQualifier) > 0 Then                     ' qualified : qualifier, then "mx"&qualifier
        If ProcInModule(oProj, sQualifier, sMethod) Then ResolveProcRef = Array(sQualifier, sMethod): Exit Function
        If ProcInModule(oProj, "mx" & sQualifier, sMethod) Then ResolveProcRef = Array("mx" & sQualifier, sMethod): Exit Function
    End If

    For Each oComp In oProj.VBComponents            ' global fallback
        If oComp.Type = clVBExt_ct_StdModule Or oComp.Type = clVBExt_ct_ClassModule _
          Or oComp.Type = clVBExt_ct_MSForm Or oComp.Type = clVBExt_ct_Document Then
            If ProcInModule(oProj, oComp.Name, sMethod) Then ResolveProcRef = Array(oComp.Name, sMethod): Exit Function
        End If
    Next

End Function

'----------------------------------------------------------
'-- Purpose       : Display name (with [Get] / [Let] / [Set] prefix for properties) of a
'                   bare proc name in a module.
'-- Prerequisites : VBIDE trust access. ProcBodyLine alone is unreliable per kind, so each
'                   kind is confirmed through ProcHasKind. Order : Get first (a property
'                   citation is most often a read), then Let / Set, then Sub / Function.
'-- Invoked       : xdevUfDocumentation>JumpToReference
'-- Args          : sModuleName - component ; sProcName - bare name ; sProjName - "" = active
'-- Returns       : the display name, or "" if not found
'----------------------------------------------------------
Public Function ResolveProcDisplay( _
        ByVal sModuleName As String, _
        ByVal sProcName As String, _
        Optional ByVal sProjName As String = "") As String

Dim oCodeMod As Object 'VBIDE.CodeModule

    On Error GoTo Nope
    Set oCodeMod = ResolveCodeModule(sProjName, sModuleName)

    If ProcHasKind(oCodeMod, sProcName, clVBExt_pk_Get) Then ResolveProcDisplay = "[Get] " & sProcName: Exit Function
    If ProcHasKind(oCodeMod, sProcName, clVBExt_pk_Let) Then ResolveProcDisplay = "[Let] " & sProcName: Exit Function
    If ProcHasKind(oCodeMod, sProcName, clVBExt_pk_Set) Then ResolveProcDisplay = "[Set] " & sProcName: Exit Function
    If ProcHasKind(oCodeMod, sProcName, clVBExt_pk_Proc) Then ResolveProcDisplay = sProcName: Exit Function

Nope:
End Function

'----------------------------------------------------------
'-- Purpose       : Resolves a token that is a Public Enum name or one of its members to
'                   Array(module, enumName).
'-- Prerequisites : VBIDE trust access.
'-- Invoked       : xdevUfDocumentation>txtContent_DblClick
'-- Args          : sToken    - the cited enum name or member ; sProjName - "" = active
'-- Returns       : Array(moduleName, enumName), or Empty if unresolved
'----------------------------------------------------------
Public Function ResolveEnumRef(ByVal sToken As String, Optional ByVal sProjName As String = "") As Variant

Dim oProj    As Object 'VBIDE.VBProject
Dim oComp    As Object 'VBIDE.VBComponent
Dim oCodeMod As Object 'VBIDE.CodeModule
Dim sEnum    As String

    Set oProj = ResolveProject(sProjName)

    For Each oComp In oProj.VBComponents
        Select Case oComp.Type
            Case clVBExt_ct_StdModule, clVBExt_ct_ClassModule, clVBExt_ct_MSForm, clVBExt_ct_Document
                Set oCodeMod = oComp.CodeModule
                If oCodeMod.CountOfLines > 0 Then
                    If InStr(1, oCodeMod.Lines(1, oCodeMod.CountOfLines), sToken, vbTextCompare) > 0 Then  ' fast pre-filter
                        sEnum = EnumOfTokenInModule(oCodeMod, sToken)
                        If Len(sEnum) > 0 Then ResolveEnumRef = Array(oComp.Name, sEnum): Exit Function
                    End If
                End If
        End Select
    Next

End Function

'----------------------------------------------------------
'-- Purpose       : Body code of a procedure (from the Sub / Function / Property line to
'                   its end, trailing blanks trimmed).
'-- Prerequisites : VBIDE trust access.
'-- Invoked       : xdevUfDocumentation>RenderProc
'-- Args          : sModuleName - component ; sDisplay - display name ; sProjName - "" = active
'-- Returns       : the body source, or "" if not found
'----------------------------------------------------------
Public Function GetProcedureBody( _
        ByVal sModuleName As String, _
        ByVal sDisplay As String, _
        Optional ByVal sProjName As String = "") As String

Dim oCodeMod As Object
Dim sProc    As String
Dim lKind    As Long
Dim lBody    As Long, lStart As Long, lCount As Long, lLast As Long

    Set oCodeMod = ResolveCodeModule(sProjName, sModuleName)
    sProc = StripKindPrefix(sDisplay)
    lKind = GetProcKindFromDisplay(sDisplay)

    On Error Resume Next
    lBody = oCodeMod.ProcBodyLine(sProc, lKind)
    lStart = oCodeMod.ProcStartLine(sProc, lKind)
    lCount = oCodeMod.ProcCountLines(sProc, lKind)
    On Error GoTo 0
    If lBody = 0 Then Exit Function

    lLast = lStart + lCount - 1
    Do While lLast > lBody And Len(Trim$(oCodeMod.Lines(lLast, 1))) = 0
        lLast = lLast - 1
    Loop
    GetProcedureBody = oCodeMod.Lines(lBody, lLast - lBody + 1)

End Function

'----------------------------------------------------------
'-- Purpose       : Procedure header (comment block above the body, section dividers
'                   excluded), on demand.
'-- Prerequisites : VBIDE trust access.
'-- Invoked       : xdevUfDocumentation>RenderProc
'-- Args          : sModuleName - component ; sDisplay - display name ; sProjName - "" = active
'-- Returns       : the header text, or "" if not found
'----------------------------------------------------------
Public Function GetProcedureHeader( _
        ByVal sModuleName As String, _
        ByVal sDisplay As String, _
        Optional ByVal sProjName As String = "") As String

Dim oCodeMod As Object
Dim sProc    As String
Dim lKind    As Long
Dim lStart   As Long, lBody As Long, j As Long, sLine As String, sHeader As String

    Set oCodeMod = ResolveCodeModule(sProjName, sModuleName)
    sProc = StripKindPrefix(sDisplay)
    lKind = GetProcKindFromDisplay(sDisplay)

    On Error Resume Next
    lStart = oCodeMod.ProcStartLine(sProc, lKind)
    lBody = oCodeMod.ProcBodyLine(sProc, lKind)
    On Error GoTo 0
    If lBody = 0 Then Exit Function
    For j = lStart To lBody - 1
        sLine = oCodeMod.Lines(j, 1)
        If Trim$(sLine) Like "'*" Then If Not IsSectionDividerLine(oCodeMod, j) Then sHeader = sHeader & Mid$(LTrim$(sLine), 2) & vbCrLf
    Next
    GetProcedureHeader = RTrim$(sHeader)

End Function

'------------------------------
' IDE navigation
'------------------------------

'----------------------------------------------------------
'-- Purpose       : Brings the VBE up on a procedure : caret on the declaration line, with
'                   its header comment block scrolled into view above it.
'-- Prerequisites : VBIDE trust access.
'-- Invoked       : xdevUfDocumentation>btnGotoIDE_Click
'-- Args          : sModuleName - component ; sDisplay - display name ; sProjName - "" = active
'-- Returns       : True if the procedure was found and shown
'----------------------------------------------------------
Public Function GoToProcedureInIDE( _
        ByVal sModuleName As String, _
        ByVal sDisplay As String, _
        Optional ByVal sProjName As String = "") As Boolean

Dim oCodeMod As Object 'VBIDE.CodeModule
Dim sProc    As String
Dim lKind    As Long
Dim lBody    As Long, lStart As Long

    Set oCodeMod = ResolveCodeModule(sProjName, sModuleName)
    sProc = StripKindPrefix(sDisplay)
    lKind = GetProcKindFromDisplay(sDisplay)

    On Error Resume Next
    lBody = oCodeMod.ProcBodyLine(sProc, lKind)
    lStart = oCodeMod.ProcStartLine(sProc, lKind)
    On Error GoTo 0
    If lBody = 0 Then Exit Function

    ' ProcStartLine opens on the header comment : that is what the reader wants above the
    ' caret, but the caret itself belongs on the Sub / Function / Property line
    GoToProcedureInIDE = ShowCodePaneAt(oCodeMod, lBody, lStart)

End Function

'----------------------------------------------------------
'-- Purpose       : Brings the VBE up on a Public Enum declaration.
'-- Prerequisites : VBIDE trust access.
'-- Invoked       : xdevUfDocumentation>btnGotoIDE_Click
'-- Args          : sModuleName - component ; sEnumName - enum name ; sProjName - "" = active
'-- Returns       : True if the enum was found and shown
'-- N.B           : the declaration test is the twin of ListEnumsWithSections' : the two
'                   must stay in step, or the window shows an enum the jump cannot find
'----------------------------------------------------------
Public Function GoToEnumInIDE( _
        ByVal sModuleName As String, _
        ByVal sEnumName As String, _
        Optional ByVal sProjName As String = "") As Boolean

Dim oCodeMod As Object 'VBIDE.CodeModule
Dim i        As Long
Dim sLine    As String, sName As String
Dim lQuote   As Long

    Set oCodeMod = ResolveCodeModule(sProjName, sModuleName)

    For i = 1 To oCodeMod.CountOfLines
        sLine = Trim$(oCodeMod.Lines(i, 1))
        If LCase$(Left$(sLine, 12)) = "public enum " Then
            sName = Trim$(Mid$(sLine, 13))
            lQuote = InStr(sName, "'"): If lQuote > 0 Then sName = Trim$(Left$(sName, lQuote - 1))
            If StrComp(sName, sEnumName, vbTextCompare) = 0 Then
                GoToEnumInIDE = ShowCodePaneAt(oCodeMod, i)
                Exit Function
            End If
        End If
    Next i

End Function

'----------------------------------------------------------
'-- Purpose       : Brings the VBE up on the line that opens a tagged doc section, found by
'                   its rank in the tag's stream.
'-- Prerequisites : VBIDE trust access.
'-- Invoked       : xdevUfDocumentation>btnGotoIDE_Click
'-- Args          : sTagLetter  - stream selector ("" | "u" | "d" | "w" | "o")
'                   sModuleName - component holding the tagged comments
'                   lIndex      - 1-based rank of the section in that stream
'                   sProjName   - "" = active
'-- Returns       : True if that section exists and was shown
'-- N.B           : the rank is the only handle the window keeps (dsec::N / flat:: index),
'                   so the counting here must mirror ParseDocSections' exactly. Both count
'                   a section per "@<tag>#" comment line, in source order
'----------------------------------------------------------
Public Function GoToDocSectionInIDE( _
        ByVal sTagLetter As String, _
        ByVal sModuleName As String, _
        ByVal lIndex As Long, _
        Optional ByVal sProjName As String = "") As Boolean

Dim oCodeMod      As Object 'VBIDE.CodeModule
Dim sTag          As String, lTagLen As Long
Dim i             As Long, sLine As String, sBody As String
Dim lCommentStart As Long, bIsRem As Boolean
Dim lSeen         As Long

    If lIndex < 1 Then Exit Function
    Set oCodeMod = ResolveCodeModule(sProjName, sModuleName)

    sTag = "@" & sTagLetter          ' "@d", "@w", ... ; "@" when untagged (legacy)
    lTagLen = Len(sTag)

    For i = 1 To oCodeMod.CountOfLines
        sLine = oCodeMod.Lines(i, 1)
        lCommentStart = FindCommentStart(sLine, bIsRem)
        If lCommentStart > 0 Then
            sBody = Trim$(Mid$(sLine, lCommentStart + IIf(bIsRem, 3, 1)))
            If Left$(sBody, lTagLen + 1) = sTag & "#" Then
                lSeen = lSeen + 1
                If lSeen = lIndex Then
                    GoToDocSectionInIDE = ShowCodePaneAt(oCodeMod, i)
                    Exit Function
                End If
            End If
        End If
    Next i

End Function

'----------------------------------------------------------
'-- Purpose       : Brings the VBE up on a module's first line (a class / module node of the
'                   Reference tree carries no line of its own).
'-- Prerequisites : VBIDE trust access.
'-- Invoked       : xdevUfDocumentation>btnGotoIDE_Click
'-- Args          : sModuleName - component ; sProjName - "" = active
'-- Returns       : True if the component exists and was shown
'----------------------------------------------------------
Public Function GoToModuleInIDE( _
        ByVal sModuleName As String, _
        Optional ByVal sProjName As String = "") As Boolean

Dim oCodeMod As Object 'VBIDE.CodeModule

    On Error Resume Next
    Set oCodeMod = ResolveCodeModule(sProjName, sModuleName)
    On Error GoTo 0
    If oCodeMod Is Nothing Then Exit Function

    GoToModuleInIDE = ShowCodePaneAt(oCodeMod, 1)

End Function

'----------------------------------------------------------
'-- Purpose       : Shows the VBE, brings a code pane forward, puts the caret on a line and
'                   scrolls so that lTopLine sits at the top of the pane.
'-- Prerequisites : VBIDE trust access.
'-- Invoked       : Me>GoToDocSectionInIDE, >GoToEnumInIDE, >GoToModuleInIDE, >GoToProcedureInIDE
'-- Args          : oCodeMod   - the CodeModule ; lCaretLine - line the caret lands on
'                   lTopLine   - line to scroll to the top (0 = the caret line itself)
'-- Returns       : True once the pane is shown
'-- N.B           : SetSelection first - it scrolls to the caret on its own - then TopLine,
'                   which is only honoured while the caret stays inside the pane
'----------------------------------------------------------
Private Function ShowCodePaneAt( _
        ByVal oCodeMod As Object, _
        ByVal lCaretLine As Long, _
        Optional ByVal lTopLine As Long = 0) As Boolean 'oCodeMod = VBIDE.CodeModule

Dim oPane As Object 'VBIDE.CodePane

    If lCaretLine <= 0 Then Exit Function
    If lTopLine <= 0 Or lTopLine > lCaretLine Then lTopLine = lCaretLine

    Application.VBE.MainWindow.Visible = True

    Set oPane = oCodeMod.CodePane
    oPane.Show
    oPane.SetSelection lCaretLine, 1, lCaretLine, Len(oCodeMod.Lines(lCaretLine, 1)) + 1

    ' a header block taller than the pane would push the caret off screen : keep the caret
    If lCaretLine - lTopLine >= oPane.CountOfVisibleLines Then lTopLine = lCaretLine
    oPane.TopLine = lTopLine

    On Error Resume Next             ' refused while the VBE host window is still coming up
    Application.VBE.MainWindow.SetFocus
    On Error GoTo 0

    ShowCodePaneAt = True

End Function


'------------------------------
' Markup rendering
'------------------------------

'----------------------------------------------------------
'-- Purpose       : ASCII B-tree tokens ( |--> `--> |==> `==> | ) + ~emphasis~ -> Unicode,
'                   at display time (source files stay cp1252-safe).
'-- Prerequisites : none
'-- Invoked       : xdevUfDocumentation>lstSections_Click, >moConcTree_NodeSelected
'-- Args          : sText - the raw markup
'-- Returns       : the rendered text
'----------------------------------------------------------
Public Function PrettyTree(ByVal sText As String) As String
    sText = Replace(sText, "|==>", ChrW(clBOX_TEE) & ChrW(clBOX_DASH) & ChrW(clBOX_PLAY) & " ")
    sText = Replace(sText, "`==>", ChrW(clBOX_ELL) & ChrW(clBOX_DASH) & ChrW(clBOX_PLAY) & " ")
    sText = Replace(sText, "|-->", ChrW(clBOX_TEE) & ChrW(clBOX_DASH) & ChrW(clBOX_DASH) & " ")
    sText = Replace(sText, "`-->", ChrW(clBOX_ELL) & ChrW(clBOX_DASH) & ChrW(clBOX_DASH) & " ")
    sText = Replace(sText, "|", ChrW(clBOX_PIPE))
    PrettyTree = RenderEmphasis(sText)
End Function

'----------------------------------------------------------
'-- Purpose       : Renders paired "~...~" spans as playing-triangle emphasis marks
'                   (an unpaired "~" is left as-is ; the pair must be on one line).
'-- Prerequisites : none
'-- Invoked       : Me>PrettyTree
'-- Args          : sText - the text to scan
'-- Returns       : the text with emphasis marks
'----------------------------------------------------------
Public Function RenderEmphasis(ByVal sText As String) As String

    Dim sOut As String, sChar As String, bInEmph As Boolean, lI As Long, lN As Long
    
    lN = Len(sText)
    For lI = 1 To lN
        sChar = Mid$(sText, lI, 1)
        If sChar = "~" Then
            If Not bInEmph Then
                If HasCloser(sText, lI + 1, "~") Then
                    bInEmph = True: sOut = sOut & ChrW(clEMPH_OPEN)
                Else
                    sOut = sOut & sChar
                End If
            Else
                bInEmph = False: sOut = sOut & ChrW(clEMPH_CLOSE)
            End If
        Else
            sOut = sOut & sChar
        End If
    Next lI
    RenderEmphasis = sOut

End Function


'------------------------------
' Display-name & proc kind
'------------------------------

'----------------------------------------------------------
'-- Purpose       : True if a display name denotes a property (Get / Let / Set), False for
'                   a Sub / Function.
'-- Prerequisites : none
'-- Invoked       : xdevUfDocumentation>RenderProc
'-- Args          : sDisplay - the display name
'-- Returns       : True for a property
'----------------------------------------------------------
Public Function IsProperty(ByVal sDisplay As String) As Boolean
    IsProperty = (GetProcKindFromDisplay(sDisplay) <> clVBExt_pk_Proc)
End Function

'----------------------------------------------------------
'-- Purpose       : Strips a leading "[Get] " / "[Let] " / "[Set] " kind prefix from a
'                   display name.
'-- Prerequisites : none
'-- Invoked       : Me>GetProcedureBody, >GetProcedureHeader, >GoToProcedureInIDE ;
'                   xdevUfDocumentation>GoHistory, >JumpToReference
'-- Args          : sDisplay - the display name
'-- Returns       : the bare procedure name
'----------------------------------------------------------
Public Function StripKindPrefix(ByVal sDisplay As String) As String
Dim lEnd As Long
    StripKindPrefix = sDisplay
    If Left$(sDisplay, 1) = "[" Then
        lEnd = InStr(sDisplay, "] ")
        If lEnd > 0 Then StripKindPrefix = Mid$(sDisplay, lEnd + 2)
    End If
End Function



'----------------------------------------------------------
' Private methods
'----------------------------------------------------------

'------------------------------
' VBIDE resolution
'------------------------------

'----------------------------------------------------------
'-- Purpose       : The VBProject named sProjName ("" = active project).
'-- Prerequisites : VBIDE trust access.
'-- Invoked       : Me>ListCodeModules, >ResolveCodeModule, >ResolveEnumRef, >ResolveProcRef
'-- Args          : sProjName - project name ("" = active)
'-- Returns       : the VBProject (late-bound Object)
'----------------------------------------------------------
Private Function ResolveProject(ByVal sProjName As String) As Object 'VBIDE.VBProject
    If sProjName = "" Then
        Set ResolveProject = Application.VBE.ActiveVBProject
    Else
        Set ResolveProject = Application.VBE.VBProjects(sProjName)
    End If
End Function

'----------------------------------------------------------
'-- Purpose       : The CodeModule of a component in a project.
'-- Prerequisites : VBIDE trust access.
'-- Invoked       : Me (10 procedures)
'-- Args          : sProjName - "" = active ; sModuleName - component name
'-- Returns       : the CodeModule (late-bound Object)
'----------------------------------------------------------
Private Function ResolveCodeModule( _
        ByVal sProjName As String, _
        ByVal sModuleName As String) As Object 'VBIDE.CodeModule
    Set ResolveCodeModule = ResolveProject(sProjName).VBComponents(sModuleName).CodeModule
End Function

'----------------------------------------------------------
'-- Purpose       : True if sMethod exists in module sModuleName under any proc kind.
'-- Prerequisites : VBIDE trust access.
'-- Invoked       : Me>ResolveProcRef
'-- Args          : oProj - the VBProject ; sModuleName - component ; sMethod - bare name
'-- Returns       : True if the procedure exists
'----------------------------------------------------------
Private Function ProcInModule( _
        ByVal oProj As Object, _
        ByVal sModuleName As String, _
        ByVal sMethod As String) As Boolean 'oProj = VBIDE.VBProject

Dim oCodeMod As Object 'VBIDE.CodeModule
Dim lLine    As Long

    On Error GoTo Nope
    Set oCodeMod = oProj.VBComponents(sModuleName).CodeModule
    On Error Resume Next

    lLine = 0: lLine = oCodeMod.ProcBodyLine(sMethod, clVBExt_pk_Proc): If lLine > 0 Then ProcInModule = True: Exit Function
    lLine = 0: lLine = oCodeMod.ProcBodyLine(sMethod, clVBExt_pk_Get):  If lLine > 0 Then ProcInModule = True: Exit Function
    lLine = 0: lLine = oCodeMod.ProcBodyLine(sMethod, clVBExt_pk_Let):  If lLine > 0 Then ProcInModule = True: Exit Function
    lLine = 0: lLine = oCodeMod.ProcBodyLine(sMethod, clVBExt_pk_Set):  If lLine > 0 Then ProcInModule = True: Exit Function

    Exit Function

Nope:
End Function

'----------------------------------------------------------
'-- Purpose       : True if sProcName really exists with this kind. ProcBodyLine alone
'                   lies ; ProcOfLine confirms the real kind at the body line.
'-- Prerequisites : VBIDE trust access.
'-- Invoked       : Me>ResolveProcDisplay
'-- Args          : oCodeMod - the CodeModule ; sProcName - bare name ; lKind - vbext_ProcKind
'-- Returns       : True if the proc exists with that kind
'----------------------------------------------------------
Private Function ProcHasKind( _
        ByVal oCodeMod As Object, _
        ByVal sProcName As String, _
        ByVal lKind As Long) As Boolean 'oCodeMod = VBIDE.CodeModule, lKind = VBIDE.vbext_ProcKind

Dim lLine      As Long
Dim lFoundKind As Long 'VBIDE.vbext_ProcKind
Dim sFound     As String

    On Error Resume Next
    lLine = oCodeMod.ProcBodyLine(sProcName, lKind)
    On Error GoTo 0
    If lLine = 0 Then Exit Function
    sFound = oCodeMod.ProcOfLine(lLine, lFoundKind)
    ProcHasKind = (StrComp(sFound, sProcName, vbTextCompare) = 0) And (lFoundKind = lKind)

End Function


'------------------------------
' Proc kind
'------------------------------

'----------------------------------------------------------
'-- Purpose       : Display prefix ("[Get] " / "[Let] " / "[Set] " / "") for a proc kind.
'-- Prerequisites : none
'-- Invoked       : Me>ListProceduresWithHeaders
'-- Args          : lKind - vbext_ProcKind
'-- Returns       : the prefix
'----------------------------------------------------------
Private Function ProcKindPrefix(ByVal lKind As Long) As String 'lKind = VBIDE.vbext_ProcKind
    Select Case lKind
        Case clVBExt_pk_Get: ProcKindPrefix = "[Get] "
        Case clVBExt_pk_Let: ProcKindPrefix = "[Let] "
        Case clVBExt_pk_Set: ProcKindPrefix = "[Set] "
        Case Else:           ProcKindPrefix = ""
    End Select
End Function

'----------------------------------------------------------
'-- Purpose       : The proc kind encoded by a display name's [Get] / [Let] / [Set] prefix
'                   (Proc if none).
'-- Prerequisites : none
'-- Invoked       : Me>GetProcedureBody, >GetProcedureHeader, >GoToProcedureInIDE, >IsProperty
'-- Args          : sDisplay - the display name
'-- Returns       : the vbext_ProcKind value
'----------------------------------------------------------
Private Function GetProcKindFromDisplay(ByVal sDisplay As String) As Long
    Select Case Left$(sDisplay, 5)
        Case "[Get]": GetProcKindFromDisplay = clVBExt_pk_Get
        Case "[Let]": GetProcKindFromDisplay = clVBExt_pk_Let
        Case "[Set]": GetProcKindFromDisplay = clVBExt_pk_Set
        Case Else:    GetProcKindFromDisplay = clVBExt_pk_Proc
    End Select
End Function


'------------------------------
' Comment & section-divider scanning
'------------------------------

'----------------------------------------------------------
'-- Purpose       : 1-based position of the comment marker outside a string, or 0 if none.
'                   bIsRem signals that the marker is the Rem keyword.
'-- Prerequisites : none
'-- Invoked       : Me>GoToDocSectionInIDE, >ParseDocSections
'-- Args          : sLine  - the source line
'                   bIsRem - [out] True if the marker is "Rem"
'-- Returns       : the marker position, or 0
'----------------------------------------------------------
Private Function FindCommentStart( _
        ByVal sLine As String, _
        ByRef bIsRem As Boolean) As Long

Dim bInString As Boolean
Dim i         As Long, sChar As String

    bIsRem = False
    bInString = False

    i = 1
    Do While i <= Len(sLine)
        sChar = Mid$(sLine, i, 1)

        If sChar = """" Then
            ' "" inside a string = escaped quote
            If bInString And i < Len(sLine) Then
                If Mid$(sLine, i + 1, 1) = """" Then
                    i = i + 2
                    GoTo ContinueLoop
                End If
            End If
            bInString = Not bInString

        ElseIf Not bInString Then
            If sChar = "'" Then
                FindCommentStart = i
                Exit Function
            ElseIf (sChar = "R" Or sChar = "r") Then
                If IsRemKeyword(sLine, i) Then
                    bIsRem = True
                    FindCommentStart = i
                    Exit Function
                End If
            End If
        End If

        i = i + 1
ContinueLoop:
    Loop

    FindCommentStart = 0
End Function

'----------------------------------------------------------
'-- Purpose       : True if "Rem" at position i is an isolated token (preceded / followed
'                   by space, tab, ':' or a line edge).
'-- Prerequisites : none
'-- Invoked       : Me>FindCommentStart
'-- Args          : sLine - the source line ; i - candidate position
'-- Returns       : True if it is the Rem keyword
'----------------------------------------------------------
Private Function IsRemKeyword(ByVal sLine As String, ByVal i As Long) As Boolean

Dim sBefore As String, sAfter As String

    If i + 2 > Len(sLine) Then Exit Function
    If LCase$(Mid$(sLine, i, 3)) <> "rem" Then Exit Function

    If i = 1 Then
        sBefore = " "
    Else
        sBefore = Mid$(sLine, i - 1, 1)
    End If
    If sBefore <> " " And sBefore <> vbTab And sBefore <> ":" Then Exit Function

    If i + 3 > Len(sLine) Then
        IsRemKeyword = True
        Exit Function
    End If
    sAfter = Mid$(sLine, i + 3, 1)
    IsRemKeyword = (sAfter = " " Or sAfter = vbTab Or sAfter = ":")

End Function

'----------------------------------------------------------
'-- Purpose       : Applies every dash-bar section divider found in [lFromLine, lToLine]
'                   to curL1 / curL2 / curL3, in order. Level is set by the divider width :
'                   >= 45 dashes -> L1, >= 20 -> L2, else L3.
'-- Prerequisites : none
'-- Invoked       : Me>ListEnumsWithSections, >ListProceduresWithHeaders
'-- Args          : oCodeMod          - the CodeModule
'                   lFromLine, lToLine - scan range
'                   curL1/L2/L3        - [in/out] running section context
'----------------------------------------------------------
Private Sub ScanSectionsInRange( _
        ByVal oCodeMod As Object, _
        ByVal lFromLine As Long, ByVal lToLine As Long, _
        ByRef curL1 As String, ByRef curL2 As String, ByRef curL3 As String) 'oCodeMod = VBIDE.CodeModule

Dim j As Long, sName As String, lLenAbove As Long, lLevel As Long

    For j = lFromLine To lToLine
        If j >= 2 And j < oCodeMod.CountOfLines Then
            lLenAbove = DashBarLen(oCodeMod.Lines(j - 1, 1))
            If lLenAbove >= 5 And DashBarLen(oCodeMod.Lines(j + 1, 1)) >= 5 And DashBarLen(oCodeMod.Lines(j, 1)) = 0 Then
                sName = CommentText(oCodeMod.Lines(j, 1))
                If Len(sName) > 0 Then
                    If Left$(sName, 1) <> "-" And Left$(sName, 1) <> "=" Then
                        If lLenAbove >= 45 Then
                            lLevel = 1
                        ElseIf lLenAbove >= 20 Then
                            lLevel = 2
                        Else
                            lLevel = 3
                        End If
                        Select Case lLevel
                            Case 1: curL1 = sName: curL2 = "": curL3 = ""
                            Case 2: curL2 = sName: curL3 = ""
                            Case 3: curL3 = sName
                        End Select
                    End If
                End If
            End If
        End If
    Next

End Sub

'----------------------------------------------------------
'-- Purpose       : Comment text of a line (leading apostrophe removed, trimmed).
'-- Prerequisites : none
'-- Invoked       : Me>IsFlankedName, >ScanSectionsInRange
'-- Args          : sInput - the source line
'-- Returns       : the comment text
'----------------------------------------------------------
Private Function CommentText(ByVal sInput As String) As String
Dim sText As String
    sText = Trim$(sInput)
    If Left$(sText, 1) = "'" Then sText = Trim$(Mid$(sText, 2))
    CommentText = sText
End Function

'----------------------------------------------------------
'-- Purpose       : Dash count of a pure dash-bar comment line ('----...), else 0.
'-- Prerequisites : none
'-- Invoked       : Me>IsFlankedName, >IsSectionDividerLine, >ListEnumsWithSections,
'                   >ScanSectionsInRange
'-- Args          : sInput - the source line
'-- Returns       : the dash count, or 0
'----------------------------------------------------------
Private Function DashBarLen(ByVal sInput As String) As Long
Dim sText As String, i As Long
    sText = Trim$(sInput)
    If Left$(sText, 1) <> "'" Then Exit Function
    sText = Trim$(Mid$(sText, 2))
    For i = 1 To Len(sText)
        If Mid$(sText, i, 1) <> "-" Then Exit Function
    Next
    DashBarLen = Len(sText)
End Function

'----------------------------------------------------------
'-- Purpose       : Apostrophe count if the whole trimmed line is apostrophes, else 0.
'-- Prerequisites : none
'-- Invoked       : (currently unused - kept as the twin of DashBarLen)
'-- Args          : sInput - the source line
'-- Returns       : the apostrophe count, or 0
'----------------------------------------------------------
Private Function ApostropheBarLen(ByVal sInput As String) As Long
Dim sText As String, i As Long
    sText = Trim$(sInput)
    If Len(sText) < 2 Then Exit Function
    For i = 1 To Len(sText)
        If Mid$(sText, i, 1) <> "'" Then Exit Function
    Next
    ApostropheBarLen = Len(sText)
End Function

'----------------------------------------------------------
'-- Purpose       : True if line i belongs to a section divider (the flanked name, or one
'                   of its dash-bars).
'-- Prerequisites : none
'-- Invoked       : Me>GetProcedureHeader, >ListProceduresWithHeaders
'-- Args          : oCodeMod - the CodeModule ; i - the line index
'-- Returns       : True if it is part of a divider
'----------------------------------------------------------
Private Function IsSectionDividerLine(ByVal oCodeMod As Object, ByVal i As Long) As Boolean 'oCodeMod = VBIDE.CodeModule
    If IsFlankedName(oCodeMod, i) Then IsSectionDividerLine = True: Exit Function
    If DashBarLen(oCodeMod.Lines(i, 1)) >= 5 Then
        If i + 1 <= oCodeMod.CountOfLines Then If IsFlankedName(oCodeMod, i + 1) Then IsSectionDividerLine = True: Exit Function
        If i - 1 >= 1 Then If IsFlankedName(oCodeMod, i - 1) Then IsSectionDividerLine = True
    End If
End Function

'----------------------------------------------------------
'-- Purpose       : True if line i is a comment name flanked above & below by dash-bars
'                   (a section name).
'-- Prerequisites : none
'-- Invoked       : Me>IsSectionDividerLine
'-- Args          : oCodeMod - the CodeModule ; i - the line index
'-- Returns       : True if it is a flanked section name
'----------------------------------------------------------
Private Function IsFlankedName(ByVal oCodeMod As Object, ByVal i As Long) As Boolean 'oCodeMod = VBIDE.CodeModule
Dim sText As String
    If i < 2 Or i >= oCodeMod.CountOfLines Then Exit Function
    If DashBarLen(oCodeMod.Lines(i - 1, 1)) < 5 Then Exit Function
    If DashBarLen(oCodeMod.Lines(i + 1, 1)) < 5 Then Exit Function
    If DashBarLen(oCodeMod.Lines(i, 1)) > 0 Then Exit Function          ' i is a bar, not a name
    sText = CommentText(oCodeMod.Lines(i, 1))
    If Len(sText) = 0 Then Exit Function
    If Left$(sText, 1) = "-" Or Left$(sText, 1) = "=" Then Exit Function ' proc-header content line
    IsFlankedName = True
End Function


'------------------------------
' Enum scanning
'------------------------------

'----------------------------------------------------------
'-- Purpose       : If sToken is a Public Enum name or member in this module, returns the
'                   enum's name, else "".
'-- Prerequisites : none
'-- Invoked       : Me>ResolveEnumRef
'-- Args          : oCodeMod - the CodeModule ; sToken - the cited token
'-- Returns       : the enum name, or ""
'----------------------------------------------------------
Private Function EnumOfTokenInModule( _
        ByVal oCodeMod As Object, _
        ByVal sToken As String) As String 'oCodeMod = VBIDE.CodeModule

Dim i As Long, sLine As String, sCurEnum As String, bInEnum As Boolean, sName As String, lQuote As Long, sMember As String

    For i = 1 To oCodeMod.CountOfLines
        sLine = Trim$(oCodeMod.Lines(i, 1))
        If Not bInEnum Then
            If LCase$(Left$(sLine, 12)) = "public enum " Then
                sName = Trim$(Mid$(sLine, 13)): lQuote = InStr(sName, "'"): If lQuote > 0 Then sName = Trim$(Left$(sName, lQuote - 1))
                sCurEnum = sName: bInEnum = True
                If StrComp(sName, sToken, vbTextCompare) = 0 Then EnumOfTokenInModule = sName: Exit Function
            End If
        Else
            If LCase$(sLine) = "end enum" Then
                bInEnum = False
            Else
                sMember = MemberNameOfLine(sLine)
                If Len(sMember) > 0 Then
                    If StrComp(sMember, sToken, vbTextCompare) = 0 Then EnumOfTokenInModule = sCurEnum: Exit Function
                End If
            End If
        End If
    Next

End Function

'----------------------------------------------------------
'-- Purpose       : Member identifier of an enum body line ("" for a commented-out line ;
'                   strips "= value" and any trailing comment).
'-- Prerequisites : none
'-- Invoked       : Me>EnumOfTokenInModule
'-- Args          : sLine - the (trimmed) enum body line
'-- Returns       : the member identifier, or ""
'----------------------------------------------------------
Private Function MemberNameOfLine(ByVal sLine As String) As String
Dim sName As String, lPos As Long
    If Len(sLine) = 0 Or Left$(sLine, 1) = "'" Then Exit Function
    sName = sLine
    lPos = InStr(sName, "="): If lPos > 0 Then sName = Left$(sName, lPos - 1)
    lPos = InStr(sName, "'"): If lPos > 0 Then sName = Left$(sName, lPos - 1)
    MemberNameOfLine = Trim$(sName)
End Function


'------------------------------
' Rendering
'------------------------------

'----------------------------------------------------------
'-- Purpose       : True if sCloser occurs before the next line break, from lFromPos on.
'-- Prerequisites : none
'-- Invoked       : Me>RenderEmphasis
'-- Args          : sText - the text ; lFromPos - start position ; sCloser - the closing char
'-- Returns       : True if a closer is found on this line
'----------------------------------------------------------
Private Function HasCloser(ByVal sText As String, ByVal lFromPos As Long, ByVal sCloser As String) As Boolean
Dim lJ As Long, sChar As String
    For lJ = lFromPos To Len(sText)
        sChar = Mid$(sText, lJ, 1)
        If sChar = vbCr Or sChar = vbLf Then Exit Function
        If sChar = sCloser Then HasCloser = True: Exit Function
    Next lJ
End Function


