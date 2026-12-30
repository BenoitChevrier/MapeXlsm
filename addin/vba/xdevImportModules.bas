Attribute VB_Name = "xdevImportModules"
'******************************************************************************
' MapeXlsm project - (c) B. Chevrier
' SPDX-License-Identifier: LicenseRef-MapeXlsm-1.1
' Licensed under the MapeXlsm License 1.1
' https://mapexlsm.fr/licence
' Third-party notices : see the NOTICE file
'******************************************************************************

'------------------------------------------------------------------------------
'
' Module name   : xdevImportModules
' Purpose       : Dev-only. Reimports into this workbook every module dropped in the
'                 _tmp_src staging folder, one at a time, keeping a restorable copy of
'                 what it replaces. Written for the code-documentation campaign, where
'                 modules are edited outside the VBE and handed back in bulk.
' Depends on    : nothing. Self-contained on purpose, exactly like xdevBuildAddIn : it
'                 runs while other components are being removed, so a call into addin\vba\
'                 could land in a module that no longer exists. Windows only (VBIDE).
'
'------------------------------------------------------------------------------


'--------------------------------------
' Methods
'--------------------------------------
' Public  xdevReimportTmpSrc        ()                                              : reimports every module staged in _tmp_src
' Private StagingFolder             () As String                                    : the _tmp_src folder beside the working add-in
' Private StagedFiles               (sFolder) As Collection                          : the .bas / .cls / .frm files to reimport
' Private ComponentExists           (sName) As Boolean                              : True if the project holds that component
' Private BackupFolder              () As String                                    : creates the timestamped restore folder
' Private ReleaseMapsAndAppEvents   ()                                              : tears the add-in's live objects down
'--------------------------------------

Option Explicit

'----- Module constants
Private Const csTMP_FOLDER              As String = "_tmp_src"
Private Const csARCHIVES_ROOT           As String = "_archives_dev"         ' beside _workbench ; twin of xdevBuildAddIn.csDIR_ARCHIVES
Private Const csBACKUP_ROOT             As String = "_xlam_src_archives"    ' in csARCHIVES_ROOT ; twin of xdevBuildAddIn.csDIR_SRCBACKUP
Private Const csSELF                    As String = "xdevImportModules"

'-- Home-made vbext_ComponentType values : no reference to the VBA extensibility library
Private Const clCT_STDMODULE            As Long = 1
Private Const clCT_CLASSMODULE          As Long = 2
Private Const clCT_MSFORM               As Long = 3


'--------------------------------------
' Methods
'--------------------------------------

'----------------------------------------------------------
'-- Purpose       : Reimports every module staged in _tmp_src : the current component is
'                   exported to a timestamped restore folder, removed, and replaced by the
'                   staged file. Reports what it did, and what it refused to do.
'-- Prerequisites : "Trust access to the VBA project object model" ; no UserForm displayed
'                   and no map loaded, since removing a class that still has live instances
'                   resets the project and loses everything this procedure is doing.
'-- Invoked       : by hand, from the Immediate window or the VBE
'-- Args          : none
'-- N.B           : Remove then Import, never AddFromFile in place : an in-place rewrite
'                   drops the procedure attributes, and Item.VB_UserMemId = 0 is what makes
'                   gpcTable and gpcSortableList answer to tbl(list, key). Losing it would
'                   break them silently
'----------------------------------------------------------
Public Sub xdevReimportTmpSrc()

Dim sFolder     As String
Dim sBackup     As String
Dim oFiles      As Collection
Dim v           As Variant
Dim sFile       As String
Dim sBase       As String
Dim sReport     As String
Dim sSkipped    As String
Dim sTwins      As String
Dim lDone       As Long
Dim lCount      As Long

'---- Guards. Each one is a state that would make the run destructive rather than useless
    On Error Resume Next
    lCount = Application.VBE.ActiveVBProject.VBComponents.Count
    If Err.Number <> 0 Then
        On Error GoTo 0
        MsgBox "Access to the VBA project object model is not granted." & vbCrLf & vbCrLf & _
               "File > Options > Trust Center > Trust Center Settings > Macro Settings.", _
               vbExclamation, "Reimport"
        Exit Sub
    End If
    On Error GoTo 0

    If VBA.UserForms.Count > 0 Then
        MsgBox "A UserForm is still displayed. Close it first : removing a class while an " & _
               "instance is alive resets the project.", vbExclamation, "Reimport"
        Exit Sub
    End If

    lCount = 0
    On Error Resume Next
    lCount = ThisWorkbook.Maps.Count
    On Error GoTo 0
    If lCount > 0 Then
        MsgBox lCount & " map(s) still loaded. Close their workbooks first : their objects " & _
               "are live instances of the classes about to be replaced.", vbExclamation, "Reimport"
        Exit Sub
    End If

    sFolder = StagingFolder()
    If Len(sFolder) = 0 Then
        MsgBox "No '" & csTMP_FOLDER & "' folder found beside the add-in, in " & _
               ThisWorkbook.Path & ".", vbExclamation, "Reimport"
        Exit Sub
    End If

    Set oFiles = StagedFiles(sFolder)
    If oFiles.Count = 0 Then
        MsgBox "'" & sFolder & "' holds no .bas, .cls or .frm file.", vbInformation, "Reimport"
        Exit Sub
    End If

'---- One restore point for the whole run, taken before anything is removed
    sBackup = BackupFolder()

'---- The live objects are torn down before their classes are replaced
    ReleaseMapsAndAppEvents

    For Each v In oFiles
        sFile = CStr(v)
        sBase = Left$(sFile, InStrRev(sFile, ".") - 1)

        If StrComp(sBase, csSELF, vbTextCompare) = 0 Or StrComp(sBase, "ThisWorkbook", vbTextCompare) = 0 Then
            sSkipped = sSkipped & vbCrLf & "  " & sBase
        Else
            If ComponentExists(sBase) Then
                ThisWorkbook.VBProject.VBComponents(sBase).Export sBackup & "\" & sFile
                ThisWorkbook.VBProject.VBComponents.Remove ThisWorkbook.VBProject.VBComponents(sBase)
            End If
            ThisWorkbook.VBProject.VBComponents.Import sFolder & "\" & sFile

        '-- a removal that VBA defers leaves the old component in place, so the import lands
        '   as <name>1 and the project keeps running on the stale code. Loud check, not silent
            If ComponentExists(sBase & "1") Then sTwins = sTwins & vbCrLf & "  " & sBase & "1"

            lDone = lDone + 1
            Debug.Print "reimported : " & sBase
        End If
    Next v

    sReport = lDone & " module(s) reimported from " & sFolder & "." & vbCrLf & vbCrLf & _
              "Restore point : " & sBackup & vbCrLf & vbCrLf & _
              "The add-in is inert until ResetMapsAndAppEvents (xdevUtils), or until Excel is opened again."
    If Len(sSkipped) > 0 Then sReport = sReport & vbCrLf & vbCrLf & "Skipped :" & sSkipped
    If Len(sTwins) > 0 Then _
        sReport = sReport & vbCrLf & vbCrLf & _
                  "Duplicated components, the removal did not take effect : " & sTwins & vbCrLf & _
                  "Delete them by hand and rerun, the project is running on stale code."

    MsgBox sReport, IIf(Len(sTwins) > 0, vbExclamation, vbInformation), "Reimport"

End Sub


'----------------------------------------------------------
'-- Purpose       : The _tmp_src folder, beside the working add-in : both live in _workbench
'-- Prerequisites : none
'-- Invoked       : Me>xdevReimportTmpSrc
'-- Args          : none
'-- Returns       : the folder path, or "" when it does not exist
'----------------------------------------------------------
Private Function StagingFolder() As String

    If CreateObject("Scripting.FileSystemObject").FolderExists(ThisWorkbook.Path & "\" & csTMP_FOLDER) Then _
        StagingFolder = ThisWorkbook.Path & "\" & csTMP_FOLDER

End Function

'----------------------------------------------------------
'-- Purpose       : The staged module files, collected in one pass.
'-- Prerequisites : sFolder exists
'-- Invoked       : Me>xdevReimportTmpSrc
'-- Args          : sFolder - the staging folder
'-- Returns       : a collection of file names, extension included
'-- N.B           : collected before anything else runs, because Dir$ keeps one search state
'                   for the whole application : a second Dir$ started inside the loop would
'                   silently take over the first one
'----------------------------------------------------------
Private Function StagedFiles(ByVal sFolder As String) As Collection

Dim oOut    As New Collection
Dim vExt    As Variant
Dim sFile   As String

    For Each vExt In Array("*.bas", "*.cls", "*.frm")
        sFile = Dir$(sFolder & "\" & vExt)
        Do While Len(sFile) > 0
            oOut.Add sFile
            sFile = Dir$
        Loop
    Next vExt

    Set StagedFiles = oOut

End Function

'----------------------------------------------------------
'-- Purpose       : True if the project holds a component of that name.
'-- Prerequisites : VBIDE trust access
'-- Invoked       : Me>xdevReimportTmpSrc
'-- Args          : sName - the component name
'-- Returns       : True if it exists
'----------------------------------------------------------
Private Function ComponentExists(ByVal sName As String) As Boolean

Dim oComp As Object

    On Error Resume Next
    Set oComp = ThisWorkbook.VBProject.VBComponents(sName)
    On Error GoTo 0
    ComponentExists = Not oComp Is Nothing

End Function

'----------------------------------------------------------
'-- Purpose       : Creates and returns the timestamped folder that holds the components
'                   about to be replaced, under _archives_dev\_xlam_src_archives, beside _workbench.
'-- Prerequisites : none
'-- Invoked       : Me>xdevReimportTmpSrc
'-- Args          : none
'-- Returns       : the created folder path
'----------------------------------------------------------
Private Function BackupFolder() As String

Dim oFso    As Object
Dim sRoot   As String
Dim sOut    As String

    Set oFso = CreateObject("Scripting.FileSystemObject")

    sRoot = oFso.GetParentFolderName(ThisWorkbook.Path) & "\" & csARCHIVES_ROOT
    If Not oFso.FolderExists(sRoot) Then oFso.CreateFolder sRoot
    sRoot = sRoot & "\" & csBACKUP_ROOT
    If Not oFso.FolderExists(sRoot) Then oFso.CreateFolder sRoot

    sOut = sRoot & "\reimport-" & Format$(Now, "yyyymmdd-hhnnss")
    oFso.CreateFolder sOut
    BackupFolder = sOut

End Function

'----------------------------------------------------------
'-- Purpose       : Tears down the add-in's live objects (events sink, model, libraries)
'-- Prerequisites : none
'-- Invoked       : Me>xdevReimportTmpSrc
'-- Args          : none
'-- N.B           : replacing the class of a live object resets the project without any teardown, and Excel
'                   can then no longer quit
'-- N.B           : nothing recreates them : the add-in stays inert until xdevUtils>ResetMapsAndAppEvents, or
'                   until Excel is opened again
'-- N.B           : deliberate twin of xdevImportCodeEdits>ReleaseMapsAndAppEvents, this module being
'                   self-contained. Hence no handler : an error is shown by VBA itself, before any removal
'----------------------------------------------------------
Private Sub ReleaseMapsAndAppEvents()

    Set ThisWorkbook.AppEvtMngr = Nothing
    If Not ThisWorkbook.Maps Is Nothing Then
        ThisWorkbook.Maps.ShutDown
        Set ThisWorkbook.Maps = Nothing
    End If

End Sub

