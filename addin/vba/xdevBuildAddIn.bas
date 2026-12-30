Attribute VB_Name = "xdevBuildAddIn"
'******************************************************************************
' MapeXlsm project - (c) B. Chevrier
' SPDX-License-Identifier: LicenseRef-MapeXlsm-1.1
' Licensed under the MapeXlsm License 1.1
' https://mapexlsm.fr/licence
' Third-party notices : see the NOTICE file
'******************************************************************************

'------------------------------------------------------------------------------
'
' Module name   : xdevBuildAddin
' Purpose       : Dev build tooling (Windows only). Lives in the committed .xlsm seed
'                 and is mirrored to addin\vba\ for versioning, but is never imported into a
'                 built add-in.
'                 Self-contained : no dependency on any other project
'                 module (so it compiles standalone in the code-less seed).
'                 MakeXlsmSeed : regenerates the seed from the current .xlam.
'                 BuildAddin   : builds the Dev / User .xlam from the seed.
'                 Round-trip   : xlam -> MakeXlsmSeed -> seed.xlsm -> BuildAddin -> xlam
' Depends on    : VBIDE trust access ; scripts\build\extract-ribbon_xml.ps1, scripts\build\inject-ribbon_xml.ps1
'                 (ribbon customUI, which VBA cannot handle). Windows PowerShell 5.1.
'
'------------------------------------------------------------------------------


'--------------------------------------
' Methods
'--------------------------------------
'
' === MakeXlsmSeed file building methods ===
' Public  MakeXlsmSeed              ()                                          : regenerates the .xlsm seed from the current .xlam
' Private TrustOK                   () As Boolean                               : True if VBA-project access is trusted
' Private BackupAndRefreshSrc       (sSrc)                                      : backs up addin\vba\ then empties it (module files)
' Private ExportModulesTo           (sSrc)                                      : exports every std/class/form component to addin\vba\
' Private ExportThisWorkbookTo      (sDir)                                      : exports ThisWorkbook to addin\workbook\
' Private StripBlankLinesAfterHeader (sFile)                                    : removes the blank lines an import piled up at the top of a module file
' Private ExtractRibbon             (sTools, sRibbonXml)                        : SaveCopyAs temp -> PS extract customUI -> del temp
' Private CopyReferences            (wbDest)                                    : copies the current project's references (by GUID) + verifies the 5
' Private HasRefGuid                (wb, sGuid) As Boolean                      : True if wb references that GUID
' Private CommentThisWorkbookInto   (wbDest)                                    : copies ThisWorkbook code, each line prefixed with the marker
' Private CopySheetsWithCodenames   (wbDest)                                    : copies every worksheet and forces its codename via VBIDE
'
' === Building add-in methods ===
' Public  BuildAddinUser            ()                                          : builds the distributable .xlam (excludes xdev*)
' Public  BuildAddinDev             ()                                          : builds the dev .xlam (includes xdev*)
' Private BuildAddin                (bDev)                                      : core build : copy seed -> import src -> uncomment -> .xlam
' Private SeedVersion               () As String                                : version parsed from the seed filename
' Private EnsureReferences          (wb)                                        : verifies the 5 refs, offers to add missing ones
' Private MissingRefs               (wb) As String                              : the expected reference GUIDs absent from wb
' Private RemoveCodeModules         (wb)                                        : removes all std/class/form components
' Private ImportSrcModules          (wb, sSrc, bDev)                            : imports addin\vba\ modules (User skips xdev*)
' Private UncommentThisWorkbook     (wb)                                        : strips the marker from ThisWorkbook code
'
' === Shell & paths methods ===
' Private RunPS                     (sScript, sArgs) As Long                    : runs a PowerShell script and waits ; returns its exit code
' Private TempDirLong               () As String                                : OS temp folder as a long path (expands the 8.3 form)
' Private PathIn                    (sSubfolder, [sFile]) As String             : builds a path under the repo root
' Private IsSeedWorkbook            () As Boolean                               : True if the running workbook is the seed
' Private DistDir                   () As String                                : the published folder (git repo)
' Private RepoBesideWorkbench       () As String                                : the repository beside _workbench, found by its content
' Private WorkRoot                  () As String                                : dist's parent (build outputs + backups)
' Private ArchiveFolder             (sSubfolder) As String                      : an archive folder under _archives_dev, created when missing
'
' === Versioning helpers ===
' Private ReadVersionFile           () As String                                : reads dist\VERSION (single source)
' Private WriteVersionFile          (sVersion)                                  : writes dist\VERSION
' Private StampBuild                (wb, sVersion, bDev)                        : stamps the version and the build variant into the built .xlam
' Private StampLibraryVersion       (sFileName, sVersion)                       : writes the version into a shipped library marker (MxLibTech!A4)
' Private CleanPackage              (sFile)                                     : takes the personal traces out of a closed Excel file, through PowerShell
' Private LibraryHash               (sFileName) As String                       : SHA-256 of a shipped library, through PowerShell
' Private PackageRelease            (sXlam, sVersion) As String                 : User build : the release zip (add-in + libraries + texts)
' Public  xdevArchiveLibraries      ()                                          : on-demand versioned snapshot of the three libraries
' Private ArchiveLibraryFile        (ByVal sLibraryPath As String, _
'                                    ByVal sVersion As String) As Boolean       : archives one library when changed
' === Seed building check ===
' Public  xdevCheckSeedFresh        ()                                          : warns if the seed is stale vs the working .xlam
' Private DriftThisWorkbook         (wbSeed) As String                          : ThisWorkbook code drift (marker-stripped)
' Private NormalizedCode            (cm, bStripMarker) As String                : normalizes string for comparison
' Private DriftSheets               (wbSeed) As String                          : worksheet set / codename drift
' Private DriftRefs                 (wbSeed) As String                          : references drift
'
' === Add-in building check ===
' Private SmokeTestAddin            (sXlam) As String                           : post-build open + compile check ("" = OK)
' Private HasComponent              (wb, sName) As Boolean                      : True if wb has that VB component
'
' === dev xlam update ===
' Private PromoteDevBuild           (sOut) As String                            : archives + replaces the working add-in with the dev build
' Private FileLocked                (sPath) As Boolean                          : True if the file is open/locked
'
' === Dist repo check ===
' Public  xdevCheckRepoLayout       ()                                          : reports present/missing repo folders & files
' Private LayoutLine                (bOk, sName) As String                      : formats one [OK]/[MISSING] line
' Private CountSrcFiles             () As Long                                  : counts .bas/.cls/.frm in addin\vba\
'--------------------------------------

Option Explicit

'----- Module constants

'-- Repo & workroot layout : folder names
Private Const csDIR_ADDIN           As String = "addin"                         ' what builds the add-in ; the seed lives here
Private Const csDIR_SRC             As String = "addin\vba"                     ' modules, classes, forms : imported by the build
Private Const csDIR_WORKBOOK        As String = "addin\workbook"                ' ThisWorkbook : copied by the build, never imported
Private Const csDIR_RIBBON          As String = "addin\ribbon"
Private Const csDIR_TOOLS           As String = "scripts\build"                 ' the PowerShell tools the build calls
Private Const csDIR_LIBRARIES       As String = "libraries"                     ' the two shipped libraries : stamped, hashed and zipped by the build
Private Const csDIR_BUILD           As String = "build"
Private Const csDIR_WORKBENCH       As String = "_workbench"                   ' beside dist : the working add-in and _tmp_src, never published
Private Const csDIR_ARCHIVES        As String = "_archives_dev"                 ' the dev archives, beside dist : never published
Private Const csDIR_SRCBACKUP       As String = "_xlam_src_archives"            ' in csDIR_ARCHIVES : addin\vba\ as it was before each export
Private Const csDIR_XLAMARCHIVE     As String = "_xlam_archives"                ' in csDIR_ARCHIVES : where the previous working add-in is kept
Private Const csDIR_LIBARCHIVE      As String = "_librairies_archives"          ' in csDIR_ARCHIVES : versioned snapshots of the libraries

'-- File names
Private Const csRIBBON_XML          As String = "customUI14.xml"
Private Const csBUILDMODULE         As String = "xdevBuildAddIn"                ' the only code module kept in the seed
Private Const csEXTRACTTOOLNAME     As String = "extract-ribbon_xml.ps1"
Private Const csINJECTTOOLNAME      As String = "inject-ribbon_xml.ps1"
Private Const csWORKING_XLAM        As String = "MapeXlsm_dev.xlam"            ' the dev's working add-in, in _workbench

'-- deliberate twins of mxMapsLibraries>csFILENAME_PRODUCT / csFILENAME_USER
'   (this module is self-contained : it imports modules saved in addin\vba\ and can neither call nor compile against any addin\vba\ module)
Private Const csSOURCES_XLSX        As String = "MapeXlsm_Sources.xlsx"
Private Const csMYSOURCES_XLSX      As String = "MapeXlsm_MySources.xlsx"

'-- the REFERENCE library (taxonomy, code spaces, code lists) : twin of mxMapsLibraries>csFILENAME_REFERENCE
Private Const csREFERENCES_XLSX     As String = "MapeXlsm_References.xlsx"

'-- the release : the add-in under its unversioned name (an update overwrites it in place), the
'   texts shipped next to it (dist\), the zip written next to the build outputs
Private Const csRELEASE_XLAM        As String = "MapeXlsm.xlam"
Private Const csRELEASE_FOLDER      As String = "MapeXlsm"                      ' the folder the zip holds : the user copies it as it is into AddIns
Private Const csRELEASE_PREFIX      As String = "MapeXlsm_v"
Private Const csEXT_ZIP             As String = ".zip"
Private Const csINSTALL_TXT         As String = "INSTALL.txt"
Private Const csLICENSE_FILE        As String = "LICENSE"
Private Const csNOTICE_FILE         As String = "NOTICE"
Private Const csHASHTOOLNAME        As String = "hash-file.ps1"
Private Const csZIPTOOLNAME         As String = "zip-folder.ps1"
Private Const csCLEANTOOLNAME       As String = "clean-package.ps1"
'-- Output naming : <prefix><version>[<devSuffix>]<ext>
Private Const csSEED_PREFIX         As String = "MapeXlsmSeed_v"
Private Const csADDIN_PREFIX        As String = "MapeXlsm_v"
Private Const csDEV_SUFFIX          As String = "_dev"
Private Const csEXT_SEED            As String = ".xlsm"
Private Const csEXT_ADDIN           As String = ".xlam"
Private Const csDEFAULT_VERSION     As String = "1.00"

'-- library marker : sheet and row of the release version ; twins of mxMapsLibrary (csLIBTECH_SHEET, clLIBTECH_ROW_VERSION)
Private Const csLIBTECH_SHEET       As String = "MxLibTech"
Private Const clLIBTECH_ROW_VERSION As Long = 4

'-- Build internals
Private Const csPROJECT_NAME        As String = "MapeXlsm"                     ' VBProject name (default would be "VBAProject")
Private Const csDEV_PREFIX          As String = "xdev"                         ' modules excluded from the User build
Private Const csTWB_MARKER          As String = "'##"                          ' ThisWorkbook comment marker
Private Const csTEMP_SHEETCODE      As String = "zzSeedTempSheet"              ' transient default-sheet codename during the copy

'-- Custom-doc-property keys and build tokens ; must match the twins in ThisWorkbook
'  (version, build, release date) and in mxMapsInstallation (library hashes)
Private Const csVERSION_PROPERTY        As String = "MapeXlsmVersion"
Private Const csSOURCESHASH_PROPERTY    As String = "MapeXlsmSourcesSha256"
Private Const csREFERENCESHASH_PROPERTY As String = "MapeXlsmReferencesSha256"
Private Const csBUILD_PROPERTY          As String = "MapeXlsmBuild"
Private Const csRELEASEDATE_PROPERTY    As String = "MapeXlsmReleaseDate"
Private Const csBUILD_DEV               As String = "DEV"
Private Const csBUILD_USER              As String = "USER"

'-- Expected references (GUIDs) : VBA / Excel / OLE Automation / Office / MS Forms 2.0
Private Const csGUID_VBA            As String = "{000204EF-0000-0000-C000-000000000046}"
Private Const csGUID_EXCEL          As String = "{00020813-0000-0000-C000-000000000046}"
Private Const csGUID_STDOLE         As String = "{00020430-0000-0000-C000-000000000046}"
Private Const csGUID_OFFICE         As String = "{2DF8D04C-5BFA-101B-BDE5-00AA0044DE52}"
Private Const csGUID_MSFORMS        As String = "{0D452EE1-E08F-101A-852E-02608C4D0BB4}"


'--------------------------
' MakeXlsmSeed file building methods
'--------------------------

'----------------------------------------------------------
'-- Purpose       : Regenerates the committable .xlsm seed from the current .xlam :
'                   backs up + refreshes addin\vba\, extracts the ribbon, builds a fresh
'                   workbook (commented ThisWorkbook + references + xdevBuildAddin +
'                   all sheets with forced codenames), saves it, and
'                   injects the ribbon back.
'-- Prerequisites : VBIDE trust access ; run from the current .xlam ; scripts\build\*.ps1 present.
'-- Invoked       : dev, manually (VBE Immediate or a button)
'----------------------------------------------------------
Public Sub MakeXlsmSeed()

    On Error GoTo ErrH:

Dim sSrc As String, sTools As String, sRibbonXml As String
Dim sVersion As String, sSeed As String
Dim wbSeed As Workbook

    If Not TrustOK() Then Exit Sub

    sVersion = Trim$(InputBox("Seed version (e.g. 1.00) :", "MakeXlsmSeed", ReadVersionFile()))
    If Len(sVersion) = 0 Then Exit Sub                       ' cancelled
    WriteVersionFile sVersion                                ' keep dist\VERSION in sync

    sSrc = PathIn(csDIR_SRC)
    sTools = PathIn(csDIR_TOOLS)
    sRibbonXml = PathIn(csDIR_RIBBON, csRIBBON_XML)
    sSeed = PathIn(csDIR_ADDIN, csSEED_PREFIX & sVersion & csEXT_SEED)

    Application.ScreenUpdating = False
    Application.EnableEvents = False                         ' silence the add-in's app-event sink during the copy
    Application.DisplayAlerts = False

    '---- 0. Version src, refresh it, re-export every module
    BackupAndRefreshSrc sSrc
    ExportModulesTo sSrc
    ExportThisWorkbookTo PathIn(csDIR_WORKBOOK)

    '---- 1. Extract the ribbon from a (unlocked) temp copy of the current .xlam
    ExtractRibbon sTools, sRibbonXml

    '---- 2. Build the fresh seed workbook
    Set wbSeed = Workbooks.Add
    wbSeed.VBProject.Name = csPROJECT_NAME                   ' rename VBAProject -> MapeXlsm
    CopyReferences wbSeed
    CommentThisWorkbookInto wbSeed
    ImportBuildModule wbSeed, sSrc
    CopySheetsWithCodenames wbSeed

    '---- 3. Save as .xlsm, close. The ribbon is not injected here : the seed has no ribbon
    '        callbacks, so a ribbon would raise callback errors on every open. BuildAddin
    '        injects the ribbon into the built .xlam instead.
    wbSeed.SaveAs sSeed, xlOpenXMLWorkbookMacroEnabled
    wbSeed.Close SaveChanges:=False
    Set wbSeed = Nothing
    CleanPackage sSeed
    
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True

    MsgBox "Seed created :" & vbCrLf & sSeed & vbCrLf & vbCrLf & _
           csDIR_SRC & "\ backed up + refreshed, ThisWorkbook exported to " & csDIR_WORKBOOK & "\, ribbon extracted to " & _
           csDIR_RIBBON & "\" & csRIBBON_XML & "." & vbCrLf & vbCrLf & _
           "Close the current add-in now, unless you intend to fork the current .xlam " & _
           "from the new seed.", vbInformation, "MakeXlsmSeed"
    Exit Sub

ErrH:
    Dim lErr As Long, sDesc As String
    lErr = Err.Number: sDesc = Err.Description
    On Error Resume Next
    If Not wbSeed Is Nothing Then wbSeed.Close SaveChanges:=False
    Application.EnableEvents = True: Application.ScreenUpdating = True: Application.DisplayAlerts = True
    On Error GoTo 0
    MsgBox "MakeXlsmSeed failed :" & vbCrLf & "(" & lErr & ") " & sDesc, vbCritical, "MakeXlsmSeed"

End Sub

'----------------------------------------------------------
'-- Purpose       : True if VBA-project access is trusted (else warns and returns False).
'----------------------------------------------------------
Private Function TrustOK() As Boolean

    On Error Resume Next
    Dim l As Long: l = ThisWorkbook.VBProject.VBComponents.Count
    TrustOK = (Err.Number = 0)
    On Error GoTo 0
    If Not TrustOK Then _
        MsgBox "Enable 'Trust access to the VBA project object model' first " & _
               "(File > Options > Trust Center > Trust Center Settings > Macro Settings).", _
               vbExclamation, "MakeXlsmSeed"

End Function

'----------------------------------------------------------
'-- Purpose       : Backs up addin\vba\ to _archives_dev\_xlam_src_archives\src_<timestamp>, then empties
'                   addin\vba\ of its module files (so the re-export reflects exactly the current .xlam).
'----------------------------------------------------------
Private Sub BackupAndRefreshSrc(ByVal sSrc As String)
    
Dim oFso As Object
Dim sBakRoot As String
    
    Set oFso = CreateObject("Scripting.FileSystemObject")
    sBakRoot = ArchiveFolder(csDIR_SRCBACKUP)
    
    If oFso.FolderExists(sSrc) Then _
        oFso.CopyFolder sSrc, sBakRoot & "\src_" & Format$(Now, "yyyymmdd_hhnnss")
    If Not oFso.FolderExists(sSrc) Then oFso.CreateFolder sSrc
    
    On Error Resume Next ' each DeleteFile raises if no match
    oFso.DeleteFile sSrc & "\*.bas"
    oFso.DeleteFile sSrc & "\*.cls"
    oFso.DeleteFile sSrc & "\*.frm"
    oFso.DeleteFile sSrc & "\*.frx"
    On Error GoTo 0
    
End Sub

'----------------------------------------------------------
'-- Purpose       : Archives one library file into _archives_dev\_librairies_archives\ when
'                   it changed since its newest archive, under a versioned name :
'                   <base>_v<version>_<yyyymmdd_hhnnss>.xlsx. The change test compares
'                   DateLastModified (FSO.CopyFile preserves it), against every archived
'                   file sharing the library's base name - pre-scheme manual copies
'                   count as archives. 2-second slack absorbs file-system timestamp
'                   rounding. Archives the on-DISK state (last save).
'-- Prerequisites : none (a missing library file means nothing to archive)
'-- Invoked       : Me>BuildAddin, >xdevArchiveLibraries
'-- Args          : sLibraryPath - the library full path ; sVersion - stamp
'-- Returns       : True when a new archive was written
'----------------------------------------------------------
Private Function ArchiveLibraryFile(ByVal sLibraryPath As String, ByVal sVersion As String) As Boolean

Dim oFso As Object, oFile As Object
Dim sArcDir As String, sBase As String
Dim dtNewest As Date

    Set oFso = CreateObject("Scripting.FileSystemObject")
    If Not oFso.FileExists(sLibraryPath) Then Exit Function

    sArcDir = ArchiveFolder(csDIR_LIBARCHIVE)

    sBase = oFso.GetBaseName(sLibraryPath)
    For Each oFile In oFso.GetFolder(sArcDir).Files
        If LCase$(Left$(oFile.Name, Len(sBase))) = LCase$(sBase) _
           And oFile.DateLastModified > dtNewest Then dtNewest = oFile.DateLastModified
    Next

    If oFso.GetFile(sLibraryPath).DateLastModified > dtNewest + (2# / 86400#) Then
        oFso.CopyFile sLibraryPath, sArcDir & "\" & sBase & "_v" & sVersion & "_" _
            & Format$(Now, "yyyymmdd_hhnnss") & ".xlsx"
        ArchiveLibraryFile = True
    End If

End Function

'----------------------------------------------------------
'-- Purpose       : On-demand snapshot of the shipped libraries (PRODUCT, REFERENCE) and the user MySources,
'                   each archived only when it changed since its newest archive. Same
'                   mechanics and folder as the dev-build snapshot, without any build.
'-- Prerequisites : none
'-- Invoked       : dev, manually
'----------------------------------------------------------
Public Sub xdevArchiveLibraries()

Dim sVersion As String
Dim sReport As String

    sVersion = ReadVersionFile()
    
    sReport = csSOURCES_XLSX & " : " & _
              IIf(ArchiveLibraryFile(PathIn(csDIR_LIBRARIES, csSOURCES_XLSX), sVersion), "archived", "up to date") _
              & vbCrLf & _
              csREFERENCES_XLSX & " : " & _
              IIf(ArchiveLibraryFile(PathIn(csDIR_LIBRARIES, csREFERENCES_XLSX), sVersion), "archived", "up to date") _
              & vbCrLf & _
              csMYSOURCES_XLSX & " : " & _
              IIf(ArchiveLibraryFile(WorkRoot() & "\" & csMYSOURCES_XLSX, sVersion), "archived", "up to date")
    
    MsgBox sReport, vbInformation, "xdevArchiveLibraries"

End Sub


'----------------------------------------------------------
'-- Purpose       : Exports every standard / class / form component to addin\vba\.
'----------------------------------------------------------
Private Sub ExportModulesTo(ByVal sSrc As String)
    
Dim oComp As Object, sExt As String
    
    For Each oComp In ThisWorkbook.VBProject.VBComponents
        sExt = ""
        Select Case oComp.Type
            Case 1: sExt = ".bas"    ' vbext_ct_StdModule
            Case 2: sExt = ".cls"    ' vbext_ct_ClassModule
            Case 3: sExt = ".frm"    ' vbext_ct_MSForm  (exports the .frx too)
        End Select
        If Len(sExt) > 0 Then oComp.Export sSrc & "\" & oComp.Name & sExt
        If sExt = ".frm" Then StripBlankLinesAfterHeader sSrc & "\" & oComp.Name & sExt
    Next

End Sub

'----------------------------------------------------------
'-- Purpose       : Exports the ThisWorkbook document module to addin\workbook\ThisWorkbook.cls : a copy
'                   to read and diff. The build never imports it ; MakeXlsmSeed carries the code itself
'                   through the CodeModule (Me>CommentThisWorkbookInto)
'-- Prerequisites : VBIDE trust access
'-- Invoked       : Me>MakeXlsmSeed, >ExportSrc
'-- Args          : sDir - the target folder, created when missing
'----------------------------------------------------------
Private Sub ExportThisWorkbookTo(ByVal sDir As String)

Dim oFso    As Object
Dim sFile   As String

    Set oFso = CreateObject("Scripting.FileSystemObject")
    If Not oFso.FolderExists(sDir) Then oFso.CreateFolder sDir
    sFile = sDir & "\ThisWorkbook.cls"
    If oFso.FileExists(sFile) Then oFso.DeleteFile sFile
    ThisWorkbook.VBProject.VBComponents("ThisWorkbook").Export sFile
    StripBlankLinesAfterHeader sFile

End Sub

'----------------------------------------------------------
'-- Purpose       : Removes the blank lines between the attributes and the code of an exported file. Each
'                   import of a form adds one, and so does the seed for ThisWorkbook : without this step
'                   these files differ from the committed ones at every export, for no change of code
'-- Prerequisites : the file is closed
'-- Invoked       : Me>ExportModulesTo, >ExportThisWorkbookTo
'-- Args          : sFile - the exported file
'-- N.B           : works on bytes, never on decoded text : every other byte of the file is kept as it is
'-- N.B           : a file whose last attribute is not VB_Exposed is left alone
'----------------------------------------------------------
Private Sub StripBlankLinesAfterHeader(ByVal sFile As String)

Dim iFh         As Integer
Dim abFile()    As Byte
Dim abHead()    As Byte
Dim abTail()    As Byte
Dim sBytes      As String
Dim sEol        As String
Dim lHeadEnd    As Long
Dim lCode       As Long

    iFh = FreeFile
    Open sFile For Binary Access Read As #iFh
    ReDim abFile(0 To LOF(iFh) - 1)
    Get #iFh, , abFile
    Close #iFh
    sBytes = abFile

'---- lHeadEnd : the first byte after the line of the last attribute ; lCode : the first one of the code
    sEol = StrConv(vbCrLf, vbFromUnicode)
    lHeadEnd = InStrB(1, sBytes, StrConv("Attribute VB_Exposed", vbFromUnicode))
    If lHeadEnd = 0 Then Exit Sub
    lHeadEnd = InStrB(lHeadEnd, sBytes, sEol)
    If lHeadEnd = 0 Then Exit Sub
    lHeadEnd = lHeadEnd + 2
    lCode = lHeadEnd
    Do While MidB$(sBytes, lCode, 2) = sEol
        lCode = lCode + 2
    Loop
    If lCode = lHeadEnd Or lCode > LenB(sBytes) Then Exit Sub

'---- The file is written again without them
    abHead = LeftB$(sBytes, lHeadEnd - 1)
    abTail = MidB$(sBytes, lCode)
    Kill sFile
    iFh = FreeFile
    Open sFile For Binary Access Write As #iFh
    Put #iFh, , abHead
    Put #iFh, , abTail
    Close #iFh

End Sub

Public Sub ExtractRibbonStub()
Dim sT
Dim sr
    sT = PathIn(csDIR_TOOLS)
    sr = PathIn(csDIR_RIBBON, csRIBBON_XML)
    ExtractRibbon sT, sr
End Sub

'----------------------------------------------------------
'-- Purpose       : Extracts the ribbon customUI from an unlocked temp copy of the
'                   current .xlam into ribbon\customUI14.xml (VBA cannot read customUI).
'----------------------------------------------------------
Private Sub ExtractRibbon(ByVal sTools As String, ByVal sRibbonXml As String)
    
Dim sTemp As String, lRc As Long
    
    sTemp = TempDirLong() & "\mx_seedsrc_" & Format$(Now, "yyyymmdd_hhnnss") & ".xlam"
    ThisWorkbook.SaveCopyAs sTemp ' unlocked copy -> no file-lock issue
    lRc = RunPS(sTools & "\" & csEXTRACTTOOLNAME, "-Source """ & sTemp & """ -Out """ & sRibbonXml & """")
    
    On Error Resume Next
    Kill sTemp
    On Error GoTo 0
    If lRc <> 0 Then Err.Raise vbObjectError + 902, "MakeXlsmSeed", "Ribbon extraction failed (powershell exit " & lRc & ")."

End Sub

'----------------------------------------------------------
'-- Purpose       : Copies the current project's references (by GUID + version) into
'                   wbDest, then verifies the 5 expected ones are present (fail-loud).
'                   Reading the live versions is how we "know which version to add".
'----------------------------------------------------------
Private Sub CopyReferences(ByVal wbDest As Workbook)
    
Dim oRef As Object, sMissing As String, vG As Variant
    
    For Each oRef In ThisWorkbook.VBProject.References
        If Not oRef.IsBroken Then
            On Error Resume Next ' VBA / Excel already present -> AddFromGuid raises, ignore
            wbDest.VBProject.References.AddFromGuid oRef.GUID, oRef.Major, oRef.Minor
            On Error GoTo 0
        End If
    Next
    For Each vG In Array(csGUID_VBA, csGUID_EXCEL, csGUID_STDOLE, csGUID_OFFICE, csGUID_MSFORMS)
        If Not HasRefGuid(wbDest, CStr(vG)) Then sMissing = sMissing & vbCrLf & vG
    Next
    If Len(sMissing) > 0 Then Err.Raise vbObjectError + 903, "MakeXlsmSeed", "Seed is missing references :" & sMissing

End Sub

'----------------------------------------------------------
'-- Purpose       : Whether a workbook's VBA project references the library of that GUID
'-- Prerequisites : none
'-- Invoked       : Me>CopyReferences, >EnsureReferences, >MissingRefs
'-- Args          : wb    - the workbook
'                   sGuid - the library GUID
'-- Returns       : Boolean
'----------------------------------------------------------
Private Function HasRefGuid(ByVal wb As Workbook, ByVal sGuid As String) As Boolean
    
    Dim oRef As Object
    
    For Each oRef In wb.VBProject.References
        If StrComp(oRef.GUID, sGuid, vbTextCompare) = 0 Then HasRefGuid = True: Exit Function
    Next

End Function

'----------------------------------------------------------
'-- Purpose       : Copies the current ThisWorkbook code into wbDest's ThisWorkbook,
'                   each line prefixed with the marker (BuildAddin strips it to uncomment).
'----------------------------------------------------------
Private Sub CommentThisWorkbookInto(ByVal wbDest As Workbook)
    
Dim cmSrc As Object, cmDst As Object, i As Long, sBlock As String
    
    Set cmSrc = ThisWorkbook.VBProject.VBComponents("ThisWorkbook").CodeModule
    Set cmDst = wbDest.VBProject.VBComponents("ThisWorkbook").CodeModule
    If cmDst.CountOfLines > 0 Then cmDst.DeleteLines 1, cmDst.CountOfLines
    For i = 1 To cmSrc.CountOfLines
        sBlock = sBlock & csTWB_MARKER & cmSrc.Lines(i, 1) & vbCrLf
    Next
    If Len(sBlock) > 0 Then cmDst.AddFromString sBlock

End Sub

'----------------------------------------------------------
'-- Purpose       : Imports the build-add-in module (xdevBuildAddin) from addin\vba\ into the seed
'                   so the seed can run BuildAddin later.
'----------------------------------------------------------
Private Sub ImportBuildModule(ByVal wbDest As Workbook, ByVal sSrc As String)
    
Dim sFile As String: sFile = sSrc & "\" & csBUILDMODULE & ".bas"

    If Len(Dir$(sFile)) = 0 Then _
        Err.Raise vbObjectError + 904, "MakeXlsmSeed", _
                    csBUILDMODULE & ".bas not found in " & csDIR_SRC & "\ (export step)."
    wbDest.VBProject.VBComponents.Import sFile

End Sub

'----------------------------------------------------------
'-- Purpose       : Copies every worksheet into wbDest and forces each codename via the
'                   VBIDE (so we never depend on the copy preserving it). Fail-loud on
'                   any mismatch, and makes each sheet visible.
'----------------------------------------------------------
Private Sub CopySheetsWithCodenames(ByVal wbDest As Workbook)
    
Dim wsSrc As Worksheet, wsNew As Worksheet, wsTmp As Worksheet, sNewCode As String
    
'-- move the default sheet's codename out of the way (collision guard)
    Set wsTmp = wbDest.Worksheets(1)
    wbDest.VBProject.VBComponents(wsTmp.CodeName).Name = csTEMP_SHEETCODE
    
'-- copy each source worksheet, force its codename, make it visible
    For Each wsSrc In ThisWorkbook.Worksheets
        wsSrc.Copy AFTER:=wbDest.Sheets(wbDest.Sheets.Count)
        Set wsNew = wbDest.Sheets(wbDest.Sheets.Count)
        sNewCode = wsNew.CodeName
        If sNewCode <> wsSrc.CodeName Then wbDest.VBProject.VBComponents(sNewCode).Name = wsSrc.CodeName
        If wsNew.CodeName <> wsSrc.CodeName Then _
            Err.Raise vbObjectError + 905, "MakeXlsmSeed", _
            "Codename not applied for sheet '" & wsSrc.Name & "' (got '" & wsNew.CodeName & "')."
        wsNew.Visible = xlSheetVisible
    Next
    '-- drop the temp default sheet
    Application.DisplayAlerts = False
    wsTmp.Delete
    Application.DisplayAlerts = True

End Sub


'--------------------------
' Building add-in methods
'--------------------------

'----------------------------------------------------------
'-- Purpose       : Builds the distributable add-in (User) : excludes every xdev* module.
'-- Prerequisites : run from the seed workbook ; VBIDE trust access.
'-- Invoked       : dev, manually
'----------------------------------------------------------
Public Sub BuildAddinUser()
    BuildAddin False
End Sub

'----------------------------------------------------------
'-- Purpose       : Builds the dev add-in : includes every xdev* module (dev tooling + chaining).
'-- Prerequisites : run from the seed workbook ; VBIDE trust access.
'-- Invoked       : dev, manually
'----------------------------------------------------------
Public Sub BuildAddinDev()
    BuildAddin True
End Sub

'----------------------------------------------------------
'-- Purpose       : Core build. Works on a copy of the seed (the seed is never modified) :
'                   verifies references, replaces the code with addin\vba\ (variant-filtered),
'                   uncomments ThisWorkbook, turns it into an add-in, saves the .xlam.
'-- Prerequisites : run from the seed (MapExlsmSeed_vXXX.xlsm) ; VBIDE trust access.
'-- Invoked       : Me>BuildAddinDev, >BuildAddinUser
'-- Args          : bDev - True = dev variant (keeps xdev*) ; False = user variant
'----------------------------------------------------------
Private Sub BuildAddin(ByVal bDev As Boolean)

    On Error GoTo ErrH:

Dim wbCopy As Workbook
Dim sSrc As String, sBuild As String, sRibbon As String
Dim sVersion As String, sTemp As String, sOut As String
Dim sSmoke As String, sPackage As String
Dim lSecSaved As Long, lRc As Long

    If Not TrustOK() Then Exit Sub

    sVersion = SeedVersion()                        ' raises if not run from the seed
    '-- the three shipped files carry one version : stamped into both libraries before they are
    '   archived and hashed (StampBuild), since the stamp changes them
    StampLibraryVersion csSOURCES_XLSX, sVersion
    StampLibraryVersion csREFERENCES_XLSX, sVersion
    '-- after the stamp, whose save writes the traces again, and before the hashes
    CleanPackage PathIn(csDIR_LIBRARIES, csSOURCES_XLSX)
    CleanPackage PathIn(csDIR_LIBRARIES, csREFERENCES_XLSX)
    '-- dev build : snapshot the PRODUCT and REFERENCE libraries first when they changed since
    '   their newest archive - the .xlam and its shipped libraries travel together
    If bDev Then ArchiveLibraryFile PathIn(csDIR_LIBRARIES, csSOURCES_XLSX), sVersion
    If bDev Then ArchiveLibraryFile PathIn(csDIR_LIBRARIES, csREFERENCES_XLSX), sVersion
    sSrc = PathIn(csDIR_SRC)
    sBuild = WorkRoot() & "\" & csDIR_BUILD         ' build outputs live outside dist
    sRibbon = PathIn(csDIR_RIBBON, csRIBBON_XML)
    If Len(Dir$(sRibbon)) = 0 Then Err.Raise vbObjectError + 914, "BuildAddin", _
        "Ribbon XML not found : " & sRibbon & " (run MakeXlsmSeed first)."
    If Len(Dir$(sBuild, vbDirectory)) = 0 Then MkDir sBuild
    sOut = sBuild & "\" & csADDIN_PREFIX & sVersion & IIf(bDev, csDEV_SUFFIX, "") & csEXT_ADDIN
    sTemp = TempDirLong() & "\mx_build_" & Format$(Now, "yyyymmdd_hhnnss") & ".xlsm"
    
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.DisplayAlerts = False
    lSecSaved = Application.AutomationSecurity
    Application.AutomationSecurity = msoAutomationSecurityLow   ' open the copy without a macro prompt

    '---- 1. Work on a copy of the seed (the seed stays intact)
    ThisWorkbook.SaveCopyAs sTemp
    Set wbCopy = Workbooks.Open(sTemp)

    '---- 2. References (inherited from the seed) : verify, offer to add any missing
    EnsureReferences wbCopy

    '---- 3. Replace code with addin\vba\ (User excludes xdev*, Dev keeps them)
    RemoveCodeModules wbCopy
    ImportSrcModules wbCopy, sSrc, bDev

    '---- 4. Uncomment ThisWorkbook, turn into an add-in
    UncommentThisWorkbook wbCopy
    StampBuild wbCopy, sVersion, bDev
    wbCopy.IsAddin = True

    '---- 5. Save as .xlam, close, clean the temp copy
    wbCopy.SaveAs sOut, xlOpenXMLAddIn
    wbCopy.Close SaveChanges:=False
    Set wbCopy = Nothing
    On Error Resume Next
    Kill sTemp
    On Error GoTo 0

    '---- 6. Inject the ribbon into the built (closed) .xlam
    lRc = RunPS(PathIn(csDIR_TOOLS, csINJECTTOOLNAME), "-Target """ & sOut & """ -In """ & sRibbon & """")
    If lRc <> 0 Then Err.Raise vbObjectError + 913, "BuildAddin", "Ribbon injection failed (powershell exit " & lRc & ")."
    CleanPackage sOut

    '---- 7. Best-effort smoke test of the built add-in
    sSmoke = SmokeTestAddin(sOut)

    '---- 7b. User build : the release zip, from the very files the hashes were taken on
    If Not bDev Then sPackage = PackageRelease(sOut, sVersion)
    
    '---- 8. dev xlam update
    Dim sPromote As String
    If bDev Then sPromote = PromoteDevBuild(sOut)

    Application.AutomationSecurity = lSecSaved
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True

    MsgBox "Add-in built (" & IIf(bDev, "DEV", "USER") & ") :" & vbCrLf & sOut & vbCrLf & vbCrLf & _
           IIf(Len(sSmoke) = 0, "Smoke test OK.", "SMOKE TEST : " & sSmoke) & _
           IIf(Len(sPromote) > 0, vbCrLf & vbCrLf & sPromote, "") & _
           IIf(Len(sPackage) > 0, vbCrLf & vbCrLf & "Release : " & sPackage, ""), _
           IIf(Len(sSmoke) = 0, vbInformation, vbExclamation), "BuildAddin"
    
    Exit Sub

ErrH:
    Dim lErr As Long, sDesc As String
    lErr = Err.Number: sDesc = Err.Description
    On Error Resume Next
    If Not wbCopy Is Nothing Then wbCopy.Close SaveChanges:=False
    Kill sTemp
    Application.AutomationSecurity = lSecSaved
    Application.EnableEvents = True: Application.ScreenUpdating = True: Application.DisplayAlerts = True
    On Error GoTo 0
    MsgBox "BuildAddin failed :" & vbCrLf & "(" & lErr & ") " & sDesc, vbCritical, "BuildAddin"

End Sub

'----------------------------------------------------------
'-- Purpose       : Version string parsed from the seed filename (MapExlsmSeed_vXXX.xlsm -> XXX).
'                   Raises if not run from a seed workbook.
'----------------------------------------------------------
Private Function SeedVersion() As String
    
Dim s As String

    s = ThisWorkbook.Name
    If LCase$(Left$(s, Len(csSEED_PREFIX))) <> LCase$(csSEED_PREFIX) Then _
        Err.Raise vbObjectError + 910, "BuildAddin", "Run BuildAddin from the seed workbook (" & csSEED_PREFIX & "XXX.xlsm)."
    s = Mid$(s, Len(csSEED_PREFIX) + 1)                     ' "1.00.xlsm"
    If InStrRev(s, ".") > 0 Then s = Left$(s, InStrRev(s, ".") - 1)
    SeedVersion = s

End Function

'----------------------------------------------------------
'-- Purpose       : Verifies the 5 expected references ; on any missing, asks the dev and
'                   attempts to add them (best effort). Fail-loud if still missing.
'----------------------------------------------------------
Private Sub EnsureReferences(ByVal wb As Workbook)
    
Dim vG As Variant, sMissing As String
    
    sMissing = MissingRefs(wb)
    If Len(sMissing) = 0 Then Exit Sub
    If MsgBox("Missing references :" & sMissing & vbCrLf & vbCrLf & "Attempt to add them ?", _
              vbYesNo + vbExclamation, "BuildAddin") <> vbYes Then _
        Err.Raise vbObjectError + 911, "BuildAddin", "Aborted : missing references."
    For Each vG In Array(csGUID_VBA, csGUID_EXCEL, csGUID_STDOLE, csGUID_OFFICE, csGUID_MSFORMS)
        If Not HasRefGuid(wb, CStr(vG)) Then
            On Error Resume Next
            wb.VBProject.References.AddFromGuid CStr(vG), 0, 0    ' best effort : latest registered
            On Error GoTo 0
        End If
    Next
    sMissing = MissingRefs(wb)
    If Len(sMissing) > 0 Then Err.Raise vbObjectError + 912, "BuildAddin", "Still missing (add manually) :" & sMissing

End Sub

'----------------------------------------------------------
'-- Purpose       : The required references (VBA, Excel, stdole, Office, MSForms) a workbook lacks
'-- Prerequisites : none
'-- Invoked       : Me>EnsureReferences
'-- Args          : wb - the workbook
'-- Returns       : the missing GUIDs, each after a line break ; "" when none
'----------------------------------------------------------
Private Function MissingRefs(ByVal wb As Workbook) As String
    
Dim vG As Variant
    
    For Each vG In Array(csGUID_VBA, csGUID_EXCEL, csGUID_STDOLE, csGUID_OFFICE, csGUID_MSFORMS)
        If Not HasRefGuid(wb, CStr(vG)) Then MissingRefs = MissingRefs & vbCrLf & vG
    Next

End Function

'----------------------------------------------------------
'-- Purpose       : Removes every standard / class / form component (Document modules kept).
'----------------------------------------------------------
Private Sub RemoveCodeModules(ByVal wb As Workbook)

Dim oComp As Object, oNames As New Collection, v As Variant
    
    For Each oComp In wb.VBProject.VBComponents
        Select Case oComp.Type
            Case 1, 2, 3: oNames.Add oComp.Name             ' std / class / form
        End Select
    Next
    For Each v In oNames
        wb.VBProject.VBComponents.Remove wb.VBProject.VBComponents(CStr(v))
    Next

End Sub

'----------------------------------------------------------
'-- Purpose       : Imports addin\vba\ modules into wb. User variant skips every xdev* component ;
'                   Dev variant imports all (dev tooling + chaining). .frm pulls its .frx.
'----------------------------------------------------------
Private Sub ImportSrcModules(ByVal wb As Workbook, ByVal sSrc As String, ByVal bDev As Boolean)
    
Dim vExt As Variant, sFile As String, sBase As String
Dim oFiles As New Collection, v As Variant
    
    For Each vExt In Array("*.bas", "*.cls", "*.frm")
        sFile = Dir$(sSrc & "\" & vExt)
        Do While Len(sFile) > 0
            oFiles.Add sFile
            sFile = Dir$
        Loop
    Next
    For Each v In oFiles
        sFile = CStr(v)
        sBase = Left$(sFile, InStrRev(sFile, ".") - 1)
        If bDev Or LCase$(Left$(sBase, Len(csDEV_PREFIX))) <> csDEV_PREFIX Then
        wb.VBProject.VBComponents.Import sSrc & "\" & sFile
        End If
    Next

End Sub

'----------------------------------------------------------
'-- Purpose       : Strips the comment marker from every ThisWorkbook line (undo MakeXlsmSeed).
'----------------------------------------------------------
Private Sub UncommentThisWorkbook(ByVal wb As Workbook)
    
Dim cm As Object, i As Long, s As String, lM As Long
    
    Set cm = wb.VBProject.VBComponents("ThisWorkbook").CodeModule
    lM = Len(csTWB_MARKER)
    For i = 1 To cm.CountOfLines
        s = cm.Lines(i, 1)
        If Left$(s, lM) = csTWB_MARKER Then cm.ReplaceLine i, Mid$(s, lM + 1)
    Next

End Sub


'--------------------------
' Shell & paths methods
'--------------------------

'----------------------------------------------------------
'-- Purpose       : Runs a PowerShell script hidden, waits for it, returns its exit code.
'----------------------------------------------------------
Private Function RunPS(ByVal sScript As String, ByVal sArgs As String) As Long
    
Dim oSh As Object
    
    Set oSh = CreateObject("WScript.Shell")
    RunPS = oSh.Run("powershell -NoProfile -ExecutionPolicy Bypass -File """ & sScript & """ " & sArgs, 0, True)

End Function

'----------------------------------------------------------
'-- Purpose       : The OS temp folder as a long path. Environ("TEMP") returns the 8.3
'                   short form when the user name is non-ASCII ;
'                   FSO.GetFolder(...).Path expands it.
'-- N.B           : Deliberate twin of fmodFilesFunctions.GetTempDir : this module must stay self-carrying
'----------------------------------------------------------
Private Function TempDirLong() As String

Static sCachedTempDir   As String
Dim sTemp               As String

    If Len(sCachedTempDir) > 0 Then TempDirLong = sCachedTempDir: Exit Function

    #If Mac Then
        sTemp = Environ$("TMPDIR")
    #Else
        sTemp = Environ$("TEMP")
        If Len(sTemp) = 0 Then sTemp = Environ$("TMP")
        If Len(sTemp) > 0 Then _
            sTemp = CreateObject("Scripting.FileSystemObject").GetFolder(sTemp).Path
    #End If

    '-- Trailing separators dropped ; the Len > 1 guard keeps a root path from vanishing
    Do While Len(sTemp) > 1
        If Right$(sTemp, 1) <> Application.PathSeparator Then Exit Do
        sTemp = Left$(sTemp, Len(sTemp) - 1)
    Loop

    If Len(sTemp) = 0 Then _
    If Len(sTemp) = 0 Then _
        Err.Raise vbObjectError + 860, "xdevBuildAddIn.TempDirLong", _
            "No writable temporary folder could be resolved from the environment."
            
    sCachedTempDir = sTemp
    TempDirLong = sCachedTempDir

End Function

'----------------------------------------------------------
'-- Purpose       : True if the running workbook is the seed (name starts with the seed prefix).
'----------------------------------------------------------
Private Function IsSeedWorkbook() As Boolean
    IsSeedWorkbook = (LCase$(Left$(ThisWorkbook.Name, Len(csSEED_PREFIX))) = LCase$(csSEED_PREFIX))
End Function

'----------------------------------------------------------
'-- Purpose       : The repository (the published set, whatever its folder name). The seed lives in
'                   its addin\ folder ; the working .xlam lives in _workbench, beside it. Single point
'                   to relocate the repository.
'-- N.B           : a seed found outside an "addin" folder, or a working add-in outside a "_workbench"
'                   folder, raises : the repo root would be guessed wrong
'----------------------------------------------------------
Private Function DistDir() As String

Dim oFso As Object

    Set oFso = CreateObject("Scripting.FileSystemObject")
    If IsSeedWorkbook() Then
        If LCase$(oFso.GetFileName(ThisWorkbook.Path)) <> csDIR_ADDIN Then _
            Err.Raise vbObjectError + 914, "xdevBuildAddIn.DistDir", _
                "The seed must live in the repository's " & csDIR_ADDIN & " folder, not in " & ThisWorkbook.Path & "."
        DistDir = oFso.GetParentFolderName(ThisWorkbook.Path)
    Else
        If LCase$(oFso.GetFileName(ThisWorkbook.Path)) <> csDIR_WORKBENCH Then _
            Err.Raise vbObjectError + 914, "xdevBuildAddIn.DistDir", _
                "The working add-in must live in " & csDIR_WORKBENCH & ", beside the repository, not in " & ThisWorkbook.Path & "."
        DistDir = RepoBesideWorkbench()
    End If

End Function

'----------------------------------------------------------
'-- Purpose       : The repository beside _workbench : the one sibling folder holding addin\ and
'                   libraries\, whatever its name (dist, MapeXlsm, MapeXlsm-main...)
'-- Prerequisites : the running workbook is the working add-in, in _workbench
'-- Invoked       : Me>DistDir
'-- Args          : none
'-- Returns       : the folder path, without a trailing separator
'-- N.B           : none or several raise : the repo root would be guessed wrong.
'                   Deliberate twin of mxMapsLibraries.DevLibrariesFolder, which reports instead of
'                   raising (this module is self-contained)
'----------------------------------------------------------
Private Function RepoBesideWorkbench() As String

Dim oFso        As Object
Dim oFolder     As Object
Dim sFound      As String
Dim lCount      As Long

    Set oFso = CreateObject("Scripting.FileSystemObject")
    For Each oFolder In oFso.GetFolder(oFso.GetParentFolderName(ThisWorkbook.Path)).SubFolders
        If oFso.FolderExists(oFolder.Path & "\" & csDIR_ADDIN) _
           And oFso.FolderExists(oFolder.Path & "\" & csDIR_LIBRARIES) Then
            lCount = lCount + 1
            sFound = sFound & vbCrLf & oFolder.Path
            RepoBesideWorkbench = oFolder.Path
        End If
    Next oFolder

    If lCount = 0 Then Err.Raise vbObjectError + 914, "xdevBuildAddIn.RepoBesideWorkbench", _
        "No repository (a folder holding " & csDIR_ADDIN & "\ and " & csDIR_LIBRARIES & "\) beside " & ThisWorkbook.Path & "."
    If lCount > 1 Then Err.Raise vbObjectError + 914, "xdevBuildAddIn.RepoBesideWorkbench", _
        "Several repositories beside " & ThisWorkbook.Path & ", exactly one is expected :" & sFound

End Function

'----------------------------------------------------------
'-- Purpose       : The working area (dist's parent) : build outputs + src backups. Not published.
'----------------------------------------------------------
Private Function WorkRoot() As String
    WorkRoot = CreateObject("Scripting.FileSystemObject").GetParentFolderName(DistDir())
End Function

'----------------------------------------------------------
'-- Purpose       : The path of one archive folder, WorkRoot\_archives_dev\<sSubfolder>, created with
'                   its parent when missing
'-- Invoked       : Me>BackupAndRefreshSrc, >ArchiveLibraryFile, >PromoteDevBuild
'-- Args          : sSubfolder - csDIR_SRCBACKUP, csDIR_XLAMARCHIVE or csDIR_LIBARCHIVE
'-- Returns       : the folder path, without a trailing separator
'----------------------------------------------------------
Private Function ArchiveFolder(ByVal sSubfolder As String) As String

Dim oFso    As Object
Dim sParent As String

    Set oFso = CreateObject("Scripting.FileSystemObject")
    sParent = WorkRoot() & "\" & csDIR_ARCHIVES
    If Not oFso.FolderExists(sParent) Then oFso.CreateFolder sParent

    ArchiveFolder = sParent & "\" & sSubfolder
    If Not oFso.FolderExists(ArchiveFolder) Then oFso.CreateFolder ArchiveFolder

End Function

'----------------------------------------------------------
'-- Purpose       : A path under the repo root : PathIn("addin\vba") -> ...\addin\vba ;
'                   PathIn("scripts\build", "x.ps1") -> ...\scripts\build\x.ps1.
'----------------------------------------------------------
Private Function PathIn(ByVal sSubfolder As String, Optional ByVal sFile As String = "") As String
    PathIn = DistDir() & "\" & sSubfolder
    If Len(sFile) > 0 Then PathIn = PathIn & "\" & sFile
End Function


'--------------------------
' Versioning helpers
'--------------------------

'----------------------------------------------------------
'-- Purpose       : Stamps the version, the build variant, the SHA-256 of the two shipped
'                   libraries and, in the User build, the release date as custom document
'                   properties of the built .xlam (read at runtime by ThisWorkbook>MapeXlsmVersion,
'                    >IsDevBuild and mxMapsInstallation, visible in the file properties).
'-- Prerequisites : StampLibraryVersion has run on both libraries - the stamp changes them, the hashes must be taken after it
'-- N.B           : the variant is stamped, never probed : a probe by Application.Run blocks a
'                   save when it runs inside Workbook_BeforeSave.
'                   The hashes describe the shipped libraries at build time : the release zip must be
'                   made from them right away (PackageRelease), never from a later copy
'----------------------------------------------------------
Private Sub StampBuild(ByVal wb As Workbook, ByVal sVersion As String, ByVal bDev As Boolean)

Dim sSourcesHash    As String
Dim sReferencesHash As String

    sSourcesHash = LibraryHash(csSOURCES_XLSX)
    sReferencesHash = LibraryHash(csREFERENCES_XLSX)

    On Error Resume Next
    wb.CustomDocumentProperties(csVERSION_PROPERTY).Delete
    wb.CustomDocumentProperties(csBUILD_PROPERTY).Delete
    wb.CustomDocumentProperties(csSOURCESHASH_PROPERTY).Delete
    wb.CustomDocumentProperties(csREFERENCESHASH_PROPERTY).Delete
    wb.CustomDocumentProperties(csRELEASEDATE_PROPERTY).Delete
    On Error GoTo 0
    wb.CustomDocumentProperties.Add Name:=csVERSION_PROPERTY, LinkToContent:=False, _
        Type:=msoPropertyTypeString, Value:=sVersion
    wb.CustomDocumentProperties.Add Name:=csBUILD_PROPERTY, LinkToContent:=False, _
        Type:=msoPropertyTypeString, Value:=IIf(bDev, csBUILD_DEV, csBUILD_USER)
    wb.CustomDocumentProperties.Add Name:=csSOURCESHASH_PROPERTY, LinkToContent:=False, _
        Type:=msoPropertyTypeString, Value:=sSourcesHash
    wb.CustomDocumentProperties.Add Name:=csREFERENCESHASH_PROPERTY, LinkToContent:=False, _
        Type:=msoPropertyTypeString, Value:=sReferencesHash
    '-- the release date, User build only, the day of the build : a rebuild at the same version
    '   moves it. The dev build stamps none, and so always reads as covered by a licence
    If Not bDev Then _
        wb.CustomDocumentProperties.Add Name:=csRELEASEDATE_PROPERTY, LinkToContent:=False, _
            Type:=msoPropertyTypeString, Value:=Format$(Date, "yyyy-mm-dd")

End Sub
'----------------------------------------------------------
'-- Purpose       : Writes the release version into the marker sheet of a shipped library
'                   (MxLibTech, row clLIBTECH_ROW_VERSION), so that the add-in can tell at startup
'                   a library of another release (mxMapsInstallation)
'-- Prerequisites : the library exists in libraries\ of the repository
'-- Args          : sFileName - the library file name ; sVersion - the version
'-- N.B           : written only when it differs : a rebuild at the same version leaves the file,
'                   its bytes and its date untouched - ArchiveLibraryFile reads that date.
'                   The cell is formatted Text before the write : "0.974" typed into a General cell
'                   becomes the number 0.974, read back "0,974" on a French machine.
'                   Reused when already open (the dev add-in may hold it, hidden) ; otherwise
'                   opened with events off and closed again. Errors go to BuildAddin's handler,
'                   which restores EnableEvents
'----------------------------------------------------------
Private Sub StampLibraryVersion(ByVal sFileName As String, ByVal sVersion As String)

Dim oWorkbook   As Workbook
Dim sLib        As String
Dim bOpened     As Boolean
Dim bEvents     As Boolean

    sLib = PathIn(csDIR_LIBRARIES, sFileName)
    If Len(Dir$(sLib)) = 0 Then Err.Raise vbObjectError + 915, "StampLibraryVersion", _
        "Library not found, the build cannot stamp it : " & sLib

    For Each oWorkbook In Application.Workbooks
        If StrComp(oWorkbook.FullName, sLib, vbTextCompare) = 0 Then Exit For
    Next oWorkbook

    bEvents = Application.EnableEvents
    If oWorkbook Is Nothing Then
        Application.EnableEvents = False
        Set oWorkbook = Workbooks.Open(sLib, UpdateLinks:=0)
        bOpened = True
    End If

    With oWorkbook.Worksheets(csLIBTECH_SHEET).Cells(clLIBTECH_ROW_VERSION, 1)
        If CStr(.Value2) <> sVersion Then
            .NumberFormat = "@"
            .Value = sVersion
            oWorkbook.Save
        End If
    End With

    If bOpened Then oWorkbook.Close SaveChanges:=False
    Application.EnableEvents = bEvents

End Sub

'----------------------------------------------------------
'-- Purpose       : Takes out of an Excel file what Excel writes in it about the person and the machine : author,
'                   last author, folder of the last save, printer, account of a commenter
'-- Prerequisites : dist\scripts\build\clean-package.ps1 ; the file is closed
'-- Invoked       : Me>MakeXlsmSeed, >BuildAddin
'-- Args          : sFile - the full path of the file
'-- N.B           : Excel writes it all again at every save : a library saved after a build must go through a
'                   build again before it is committed
'----------------------------------------------------------
Private Sub CleanPackage(ByVal sFile As String)

Dim lRc     As Long

    lRc = RunPS(PathIn(csDIR_TOOLS, csCLEANTOOLNAME), "-Target """ & sFile & """")
    If lRc <> 0 Then Err.Raise vbObjectError + 919, "CleanPackage", _
        "Cleaning failed (powershell exit " & lRc & ") : " & sFile & ". Close the file, then run again."

End Sub

'----------------------------------------------------------
'-- Purpose       : SHA-256 of a shipped library, lower-case hexadecimal
'-- Prerequisites : dist\scripts\build\hash-file.ps1
'-- Args          : sFileName - the library file name, in libraries\ of the repository
'-- Returns       : the 64-character hash
'-- N.B           : through PowerShell (Get-FileHash) : this module is self-contained and cannot
'                   call fmodCryptoFunctions, which the add-in uses to verify the same hash
'----------------------------------------------------------
Private Function LibraryHash(ByVal sFileName As String) As String

Dim sLib    As String
Dim sOut    As String
Dim iFile   As Integer
Dim lRc     As Long

    sLib = PathIn(csDIR_LIBRARIES, sFileName)
    sOut = TempDirLong() & "\mx_hash_" & Format$(Now, "yyyymmdd_hhnnss") & ".txt"
    lRc = RunPS(PathIn(csDIR_TOOLS, csHASHTOOLNAME), "-Path """ & sLib & """ -Out """ & sOut & """")
    If lRc <> 0 Then Err.Raise vbObjectError + 917, "LibraryHash", _
        "SHA-256 failed for " & sLib & " (powershell exit " & lRc & ")."

    iFile = FreeFile
    Open sOut For Input As #iFile
    Line Input #iFile, LibraryHash
    Close #iFile
    Kill sOut

    If Len(LibraryHash) <> 64 Then Err.Raise vbObjectError + 917, "LibraryHash", _
        "Unexpected SHA-256 for " & sLib & " : '" & LibraryHash & "'."

End Function

'----------------------------------------------------------
'-- Purpose       : User build : the release zip - the add-in under its unversioned name, the two
'                   libraries it was stamped with, INSTALL.txt, LICENSE, NOTICE
'-- Prerequisites : StampBuild has hashed the libraries ; the texts exist in dist\
'-- Args          : sXlam - the built add-in ; sVersion - the version
'-- Returns       : the full path of the zip
'-- N.B           : MySources is never shipped : it lives apart, in the user's own folder.
'                   The files are staged in a temp folder first, under their final names : one folder,
'                   csRELEASE_FOLDER, copied whole into AddIns, so that nobody types its name ; and
'                   INSTALL.txt once more beside it, the first thing seen when the zip opens
'----------------------------------------------------------
Private Function PackageRelease(ByVal sXlam As String, ByVal sVersion As String) As String

Dim oFso        As Object
Dim sStage      As String
Dim sFolder     As String
Dim sZip        As String
Dim vFile       As Variant
Dim lRc         As Long

    Set oFso = CreateObject("Scripting.FileSystemObject")

    For Each vFile In Array(PathIn(csDIR_LIBRARIES, csSOURCES_XLSX), PathIn(csDIR_LIBRARIES, csREFERENCES_XLSX), _
                            PathIn(csINSTALL_TXT), PathIn(csLICENSE_FILE), PathIn(csNOTICE_FILE))
        If Not oFso.FileExists(CStr(vFile)) Then Err.Raise vbObjectError + 916, "PackageRelease", _
            "Release file missing : " & CStr(vFile)
    Next vFile

    sStage = TempDirLong() & "\mx_release_" & Format$(Now, "yyyymmdd_hhnnss")
    oFso.CreateFolder sStage
    sFolder = sStage & "\" & csRELEASE_FOLDER
    oFso.CreateFolder sFolder
    oFso.CopyFile sXlam, sFolder & "\" & csRELEASE_XLAM
    oFso.CopyFile PathIn(csDIR_LIBRARIES, csSOURCES_XLSX), sFolder & "\"
    oFso.CopyFile PathIn(csDIR_LIBRARIES, csREFERENCES_XLSX), sFolder & "\"
    oFso.CopyFile PathIn(csINSTALL_TXT), sFolder & "\"
    oFso.CopyFile PathIn(csLICENSE_FILE), sFolder & "\"
    oFso.CopyFile PathIn(csNOTICE_FILE), sFolder & "\"
    oFso.CopyFile PathIn(csINSTALL_TXT), sStage & "\"

    sZip = WorkRoot() & "\" & csDIR_BUILD & "\" & csRELEASE_PREFIX & sVersion & csEXT_ZIP
    lRc = RunPS(PathIn(csDIR_TOOLS, csZIPTOOLNAME), "-Folder """ & sStage & """ -Zip """ & sZip & """")
    oFso.DeleteFolder sStage, True
    If lRc <> 0 Then Err.Raise vbObjectError + 918, "PackageRelease", _
        "Zip failed (powershell exit " & lRc & ") : " & sZip

    PackageRelease = sZip

End Function

'----------------------------------------------------------
'-- Purpose       : Reads dist\VERSION (single line), or the default if absent.
'----------------------------------------------------------
Private Function ReadVersionFile() As String
    
Dim sPath As String, iFh As Integer
    
    sPath = DistDir() & "\VERSION"
    ReadVersionFile = csDEFAULT_VERSION
    On Error Resume Next
    If Len(Dir$(sPath)) > 0 Then
        iFh = FreeFile: Open sPath For Input As #iFh
        Line Input #iFh, ReadVersionFile
        Close #iFh
        ReadVersionFile = Trim$(ReadVersionFile)
        If Len(ReadVersionFile) = 0 Then ReadVersionFile = csDEFAULT_VERSION
    End If
    On Error GoTo 0

End Function

'----------------------------------------------------------
'-- Purpose       : Writes the version back to dist\VERSION (single source of truth).
'----------------------------------------------------------
Private Sub WriteVersionFile(ByVal sVersion As String)

Dim iFh As Integer
    
    iFh = FreeFile
    Open DistDir() & "\VERSION" For Output As #iFh
    Print #iFh, sVersion
    Close #iFh

End Sub


'--------------------------
' Seed building check
'--------------------------

'----------------------------------------------------------
'-- Purpose       : Run from the working .xlam. Warns if the committed seed is stale vs the
'                   current add-in : ThisWorkbook code, worksheet set / codenames, references.
'                   Does not compare cell contents -> regenerate the seed after any data edit.
'-- Prerequisites : VBIDE trust access ; run from the working .xlam, not the seed.
'-- Invoked       : dev, manually
'----------------------------------------------------------
Public Sub xdevCheckSeedFresh()

    On Error GoTo ErrH:

Dim sName As String, sSeed As String, sDrift As String
Dim wbSeed As Workbook, lSec As Long

    If Not TrustOK() Then Exit Sub
    If IsSeedWorkbook() Then MsgBox "Run this from the working .xlam, not the seed.", vbExclamation, "Seed freshness": Exit Sub

    sName = Dir$(PathIn(csDIR_ADDIN, csSEED_PREFIX & "*" & csEXT_SEED))
    If Len(sName) = 0 Then MsgBox "No seed found in " & PathIn(csDIR_ADDIN), vbExclamation, "Seed freshness": Exit Sub
    sSeed = PathIn(csDIR_ADDIN, sName)

    Application.EnableEvents = False
    lSec = Application.AutomationSecurity
    Application.AutomationSecurity = msoAutomationSecurityLow
    Set wbSeed = Workbooks.Open(sSeed, ReadOnly:=True)

    sDrift = DriftThisWorkbook(wbSeed) & DriftSheets(wbSeed) & DriftRefs(wbSeed)

    wbSeed.Close SaveChanges:=False
    Set wbSeed = Nothing
    Application.AutomationSecurity = lSec
    Application.EnableEvents = True

    If Len(sDrift) = 0 Then
        MsgBox "Seed in sync (ThisWorkbook / sheets / references) : " & sName & vbCrLf & vbCrLf & _
               "Note : cell contents are not compared - regenerate after any data edit.", vbInformation, "Seed freshness"
    Else
        MsgBox "Seed looks stale - run MakeXlsmSeed :" & sDrift, vbExclamation, "Seed freshness"
    End If
    Exit Sub

ErrH:
    On Error Resume Next
    If Not wbSeed Is Nothing Then wbSeed.Close SaveChanges:=False
    Application.AutomationSecurity = lSec
    Application.EnableEvents = True
    On Error GoTo 0
    MsgBox "xdevCheckSeedFresh failed : (" & Err.Number & ") " & Err.Description, vbCritical, "Seed freshness"

End Sub

'----------------------------------------------------------
'-- Purpose       : Whether the add-in's ThisWorkbook code differs from the seed's
'-- Prerequisites : none
'-- Invoked       : Me>xdevCheckSeedFresh
'-- Args          : wbSeed - the seed workbook
'-- Returns       : a report line, or ""
'----------------------------------------------------------
Private Function DriftThisWorkbook(ByVal wbSeed As Workbook) As String
    Dim cmW As Object, cmS As Object
    Set cmW = ThisWorkbook.VBProject.VBComponents("ThisWorkbook").CodeModule
    Set cmS = wbSeed.VBProject.VBComponents("ThisWorkbook").CodeModule
    If NormalizedCode(cmW, False) <> NormalizedCode(cmS, True) Then _
        DriftThisWorkbook = vbCrLf & "  - ThisWorkbook code differs"
End Function

'----------------------------------------------------------
'-- Purpose       : A module's code joined line by line, right-trimmed and without blank lines : the
'                   VBE trims trailing blanks in comments and AddFromString may add blank lines,
'                   so both sides are normalized
'-- Prerequisites : none
'-- Invoked       : Me>DriftThisWorkbook
'-- Args          : cm           - the code module
'                   bStripMarker - True removes the ThisWorkbook comment marker first (seed side)
'-- Returns       : the normalized code
'----------------------------------------------------------
Private Function NormalizedCode(ByVal cm As Object, ByVal bStripMarker As Boolean) As String
    Dim i As Long, lN As String, lM As Long
    lM = Len(csTWB_MARKER)
    For i = 1 To cm.CountOfLines
        lN = cm.Lines(i, 1)
        If bStripMarker Then If Left$(lN, lM) = csTWB_MARKER Then lN = Mid$(lN, lM + 1)
        lN = RTrim$(lN)
        If Len(lN) > 0 Then NormalizedCode = NormalizedCode & lN & vbLf
    Next
End Function

'----------------------------------------------------------
'-- Purpose       : Whether the add-in and the seed carry the same worksheets, by codename and in order
'-- Prerequisites : none
'-- Invoked       : Me>xdevCheckSeedFresh
'-- Args          : wbSeed - the seed workbook
'-- Returns       : a report line, or ""
'----------------------------------------------------------
Private Function DriftSheets(ByVal wbSeed As Workbook) As String
    
Dim ws As Worksheet, sW As String, sS As String
    
    For Each ws In ThisWorkbook.Worksheets: sW = sW & "|" & ws.CodeName: Next
    For Each ws In wbSeed.Worksheets: sS = sS & "|" & ws.CodeName: Next
    
    If sW <> sS Then DriftSheets = vbCrLf & "  - worksheet set / codenames differ"

End Function

'----------------------------------------------------------
'-- Purpose       : Whether the add-in and the seed carry the same references, in the same order
'-- Prerequisites : none
'-- Invoked       : Me>xdevCheckSeedFresh
'-- Args          : wbSeed - the seed workbook
'-- Returns       : a report line, or ""
'----------------------------------------------------------
Private Function DriftRefs(ByVal wbSeed As Workbook) As String

Dim oRef As Object, sW As String, sS As String
    
    For Each oRef In ThisWorkbook.VBProject.References: sW = sW & "|" & oRef.GUID: Next
    For Each oRef In wbSeed.VBProject.References: sS = sS & "|" & oRef.GUID: Next
    
    If sW <> sS Then DriftRefs = vbCrLf & "  - references differ"

End Function


'--------------------------
' Add-in building check
'--------------------------

'----------------------------------------------------------
'-- Purpose       : Post-build smoke test : opens the built .xlam (validates package / refs /
'                   import / uncomment) and forces a compile via Application.Run of a marker.
'                   Returns "" if OK, else the problem. Assumes events already off.
'----------------------------------------------------------
Private Function SmokeTestAddin(ByVal sXlam As String) As String
    
Dim wb As Workbook
    
    On Error GoTo Fail
    Set wb = Workbooks.Open(sXlam)
    
    If Not HasComponent(wb, "mmodCustomRibbon") Then SmokeTestAddin = "mmodCustomRibbon missing (import failed)": GoTo Done
    
    If Not HasComponent(wb, "mxMaps") Then SmokeTestAddin = "mxMaps missing (import failed)": GoTo Done
    
    If Left$(wb.VBProject.VBComponents("ThisWorkbook").CodeModule.Lines(1, 1), Len(csTWB_MARKER)) = csTWB_MARKER Then _
        SmokeTestAddin = "ThisWorkbook still commented (uncomment failed)": GoTo Done
    Application.Run "'" & wb.Name & "'!ThisWorkbook.MapeXlsmVersion"          ' forces a full compile -> raises on any compile error

Done:
    wb.Close SaveChanges:=False
    Exit Function

Fail:
    On Error Resume Next
    If Not wb Is Nothing Then wb.Close SaveChanges:=False
    On Error GoTo 0
    SmokeTestAddin = "open / compile failed : (" & Err.Number & ") " & Err.Description

End Function

'----------------------------------------------------------
'-- Purpose       : Whether a workbook's VBA project holds a component of that name
'-- Prerequisites : none
'-- Invoked       : Me>SmokeTestAddin
'-- Args          : wb    - the workbook
'                   sName - the component name
'-- Returns       : Boolean
'----------------------------------------------------------
Private Function HasComponent(ByVal wb As Workbook, ByVal sName As String) As Boolean
    Dim oComp As Object
    On Error Resume Next
    Set oComp = wb.VBProject.VBComponents(sName)
    On Error GoTo 0
    HasComponent = Not oComp Is Nothing
End Function


'--------------------------
' dev xlam update
'--------------------------

'----------------------------------------------------------
'-- Purpose       : Promotes the freshly built dev .xlam to the working add-in in _workbench :
'                   archives the previous one, then copies the new one in. Skipped (with a
'                   note) if the working add-in is open/loaded (locked).
'-- Returns       : a status line for the build message
'----------------------------------------------------------
Private Function PromoteDevBuild(ByVal sOut As String) As String
    Dim oFso As Object, sTarget As String, sArch As String
    Set oFso = CreateObject("Scripting.FileSystemObject")
    sTarget = WorkRoot() & "\" & csDIR_WORKBENCH & "\" & csWORKING_XLAM
    If oFso.FileExists(sTarget) Then
        If FileLocked(sTarget) Then
            PromoteDevBuild = "working add-in is OPEN - not replaced (copy it manually)"
            Exit Function
        End If
        sArch = ArchiveFolder(csDIR_XLAMARCHIVE)
        oFso.MoveFile sTarget, sArch & "\" & oFso.GetBaseName(sTarget) & _
            "_" & Format$(Now, "yyyymmdd_hhnnss") & "." & oFso.GetExtensionName(sTarget)
    End If
    oFso.CopyFile sOut, sTarget
    PromoteDevBuild = "promoted to working add-in : " & sTarget
End Function

'----------------------------------------------------------
'-- Purpose       : True if the file is open/locked by another process (e.g. loaded add-in).
'----------------------------------------------------------
Private Function FileLocked(ByVal sPath As String) As Boolean
    Dim iFh As Integer
    On Error Resume Next
    iFh = FreeFile
    Open sPath For Binary Access Read Write Lock Read Write As #iFh
    FileLocked = (Err.Number <> 0)
    Close #iFh
    On Error GoTo 0
End Function


'--------------------------
' Dist repo check
'--------------------------

'----------------------------------------------------------
'-- Purpose       : Reports the repo layout : which expected folders / files are present
'                   or missing. Published items live under dist\ ; build\ lives in dist's
'                   parent (work root). Dev sanity check before publishing.
'-- Invoked       : dev, manually
'----------------------------------------------------------
Public Sub xdevCheckRepoLayout()

Dim oFso As Object, s As String
    Set oFso = CreateObject("Scripting.FileSystemObject")

    s = "dist (repo) : " & DistDir() & vbCrLf & _
        "work root   : " & WorkRoot() & vbCrLf & vbCrLf & "FOLDERS (in dist)" & vbCrLf
    s = s & LayoutLine(oFso.FolderExists(PathIn(csDIR_SRC)), csDIR_SRC & "\")
    s = s & LayoutLine(oFso.FolderExists(PathIn(csDIR_WORKBOOK)), csDIR_WORKBOOK & "\")
    s = s & LayoutLine(oFso.FolderExists(PathIn(csDIR_RIBBON)), csDIR_RIBBON & "\")
    s = s & LayoutLine(oFso.FolderExists(PathIn(csDIR_TOOLS)), csDIR_TOOLS & "\")
    s = s & LayoutLine(oFso.FolderExists(PathIn(csDIR_LIBRARIES)), csDIR_LIBRARIES & "\")

    s = s & vbCrLf & "FILES (in dist)" & vbCrLf
    s = s & LayoutLine(oFso.FileExists(PathIn(csDIR_TOOLS, csEXTRACTTOOLNAME)), csDIR_TOOLS & "\" & csEXTRACTTOOLNAME)
    s = s & LayoutLine(oFso.FileExists(PathIn(csDIR_TOOLS, csINJECTTOOLNAME)), csDIR_TOOLS & "\" & csINJECTTOOLNAME)
    s = s & LayoutLine(oFso.FileExists(PathIn(csDIR_RIBBON, csRIBBON_XML)), csDIR_RIBBON & "\" & csRIBBON_XML)
    s = s & LayoutLine(oFso.FileExists(PathIn(csDIR_SRC, csBUILDMODULE & ".bas")), csDIR_SRC & "\" & csBUILDMODULE & ".bas")
    s = s & LayoutLine(oFso.FileExists(PathIn(csDIR_WORKBOOK, "ThisWorkbook.cls")), csDIR_WORKBOOK & "\ThisWorkbook.cls")
    s = s & LayoutLine(Len(Dir$(PathIn(csDIR_ADDIN, csSEED_PREFIX & "*" & csEXT_SEED))) > 0, _
                       csDIR_ADDIN & "\" & csSEED_PREFIX & "*" & csEXT_SEED)
    s = s & LayoutLine(oFso.FileExists(PathIn(csDIR_LIBRARIES, csSOURCES_XLSX)), csDIR_LIBRARIES & "\" & csSOURCES_XLSX)
    s = s & LayoutLine(oFso.FileExists(PathIn(csDIR_LIBRARIES, csREFERENCES_XLSX)), csDIR_LIBRARIES & "\" & csREFERENCES_XLSX)
    s = s & LayoutLine(oFso.FileExists(DistDir() & "\VERSION"), "VERSION")
    s = s & LayoutLine(oFso.FileExists(DistDir() & "\README.md"), "README.md")
    s = s & LayoutLine(oFso.FileExists(DistDir() & "\BUILDING.md"), "BUILDING.md")
    s = s & LayoutLine(oFso.FileExists(DistDir() & "\LICENSE"), "LICENSE")
    s = s & LayoutLine(oFso.FileExists(DistDir() & "\NOTICE"), "NOTICE")
    s = s & LayoutLine(oFso.FileExists(DistDir() & "\.gitignore"), ".gitignore")
    s = s & LayoutLine(oFso.FileExists(DistDir() & "\.gitattributes"), ".gitattributes")

    s = s & vbCrLf & "WORK ROOT (not published)" & vbCrLf
    s = s & LayoutLine(oFso.FolderExists(WorkRoot() & "\" & csDIR_WORKBENCH), csDIR_WORKBENCH & "\")
    s = s & LayoutLine(oFso.FolderExists(WorkRoot() & "\" & csDIR_BUILD), csDIR_BUILD & "\ (optional)")

    s = s & vbCrLf & csDIR_SRC & "\ modules : " & CountSrcFiles() & " (.bas/.cls/.frm)"
    MsgBox s, vbInformation, "Repo layout check"

End Sub

Private Function LayoutLine(ByVal bOk As Boolean, ByVal sName As String) As String
    LayoutLine = IIf(bOk, "  [OK]      ", "  [MISSING] ") & sName & vbCrLf
End Function

'----------------------------------------------------------
'-- Purpose       : The number of .bas, .cls and .frm files in the source folder
'-- Prerequisites : none
'-- Invoked       : Me>xdevCheckRepoLayout
'-- Args          : none
'-- Returns       : the count
'----------------------------------------------------------
Private Function CountSrcFiles() As Long
    Dim vP As Variant, sF As String, sDir As String
    sDir = PathIn(csDIR_SRC)
    For Each vP In Array("*.bas", "*.cls", "*.frm")
        sF = Dir$(sDir & "\" & vP)
        Do While Len(sF) > 0
            CountSrcFiles = CountSrcFiles + 1
            sF = Dir$
        Loop
    Next
End Function


'--------------------------
' Day-to-day export
'--------------------------

'----------------------------------------------------------
'-- Purpose       : Day-to-day source sync : backs up + refreshes dist\addin\vba from the current
'                   add-in (single source of truth), and exports ThisWorkbook to dist\addin\workbook.
'-- Prerequisites : VBIDE trust access ; run from the dev / working .xlam.
'-- Invoked       : xdevUtils>wk2
'----------------------------------------------------------
Public Sub ExportSrc()

    If Not TrustOK() Then Exit Sub
    BackupAndRefreshSrc PathIn(csDIR_SRC)                   ' backup previous -> _archives_dev\_xlam_src_archives, then wipe
    ExportModulesTo PathIn(csDIR_SRC)                       ' clean re-export
    ExportThisWorkbookTo PathIn(csDIR_WORKBOOK)
    MsgBox "Modules exported to " & PathIn(csDIR_SRC) & " (previous backed up), ThisWorkbook to " & _
           PathIn(csDIR_WORKBOOK) & ".", vbInformation, "ExportSrc"

End Sub
