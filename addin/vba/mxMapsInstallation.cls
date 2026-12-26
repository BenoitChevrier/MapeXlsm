VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "mxMapsInstallation"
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
' Class name    :   mxMapsInstallation
' Hierarchy     :   ThisWorkbook > mxMaps > mxMapsInstallation
' Purpose       :   The installation seam : answers "is this installation sound ?" and tells
'                   the user what is wrong and what to do. MapeXlsm needs three files side by
'                   side - the add-in, MapeXlsm_Sources.xlsx (PRODUCT) and
'                   MapeXlsm_References.xlsx (REFERENCE) - of one release. Two entry points :
'                   CheckAtStartup, silent when all is well, one message otherwise ; and
'                   VerifyInstallation, on demand, which also hashes both libraries.
' Depends on    :   mxMapsLibraries (discovery and its findings), mxMapsLocalizer,
'                   fmodCryptoFunctions (SHA-256), fmodFilesFunctions (whole-file read),
'                   ThisWorkbook (MapeXlsmVersion, IsDevBuild), ufWaitMessage via mxMaps
'
' N.B           :   Reads nothing itself. Finding and reading the libraries is mxMapsLibraries'
'                   business : this class runs a discovery and judges its findings - the folders
'                   searched, the candidates rejected, the libraries found per role. A duplicate
'                   makes the discovery raise by contract ; that raise is caught here by its
'                   number and reported, and the resolvers will raise it again at first use.
'
' N.B           :   Warns, never blocks, never repairs. The add-in must open for the user to read
'                   the message and fix the install ; the fail-loud contract of the resolvers
'                   guards the points of use. The remedy is always the same, the one INSTALL.txt
'                   gives : extract the whole zip of the installed release again, next to the add-in.
'
' N.B           :   the release version (MxLibTech row 4) is read with the marker, workbook closed, so it
'                   is checked at every start, User build only ; the dev build checks instead that each
'                   library sits in the libraries\ folder of its repository. The hashes cost a full read
'                   and a pure-VBA SHA-256 of 20 MB : on demand only. xdevBuildAddIn>StampBuild stamps
'                   them into the add-in, and they hold while nothing rewrites the shipped libraries.
'
' N.B           :   no state : built by mxMaps>Class_Initialize, it reaches its siblings through
'                   ThisWorkbook.Maps at call time, never at construction.
'
'------------------------------------------------------------------------------


'--------------------------------------
' Methods
'--------------------------------------
' Public  CheckAtStartup                ()                                              : startup check - silent when sound, one message otherwise
' Public  VerifyInstallation            ()                                              : on demand - the startup check plus both library hashes, always answers
' Private RunDiscovery                  ()                                              : a fresh discovery ; a duplicate is reported, anything else raises
' Private InstallationProblems          () As String                                    : what is wrong with the three files, "" when nothing
' Private RoleProblem                   (ByVal eRole As peOBJ_MXTPES_LIBROLES) As String     : what is wrong with the library of one role, "" when nothing
' Private HashProblem                   (ByVal eRole As peOBJ_MXTPES_LIBROLES, _
'                                        ByVal sProperty As String) As String           : the library of one role against its stamped hash
' Private StampedValue                  (ByVal sProperty As String) As String           : a custom document property of the add-in, "" when absent
' Private Remedy                        () As String                                    : the remedy closing a problem message, dev or User build
' Private FileNamedIn                   (ByVal cPaths As Collection, _
'                                        ByVal sFileName As String) As String           : the first full path carrying a file name, "" when none
' Private PathLines                     (ByVal cItems As Collection) As String          : full paths (libraries or strings), one indented line each
' Private GetText                       (ByVal sStringID As String) As String           : localized text, interface language
'--------------------------------------


Option Explicit

'----------------------------------------------------------
' Constants
'----------------------------------------------------------

'-- custom-doc-property keys of the library hashes ; twins of xdevBuildAddIn, which stamps them
Private Const csSOURCESHASH_PROPERTY    As String = "MapeXlsmSourcesSha256"
Private Const csREFERENCESHASH_PROPERTY As String = "MapeXlsmReferencesSha256"

'-- message layout
Private Const csITEM_BULLET             As String = "- "
Private Const csLINE_INDENT             As String = "    "


'----------------------------------------------------------
' Methods
'----------------------------------------------------------

'----------------------------------------------------------
'-- Purpose       : Startup check of the three shipped files : silent when the installation is
'                   sound, one message naming each problem and the remedy otherwise
'-- Prerequisites : the interface language is set (the message is localized)
'-- Invoked       : ThisWorkbook>Workbook_Open, after InitMapsLanguage
'-- Args          : none
'-- N.B           : warns and returns - the add-in stays open (see the class header)
'----------------------------------------------------------
Public Sub CheckAtStartup()

    On Error GoTo ErrH:

Dim sProblems As String

    RunDiscovery
    sProblems = InstallationProblems()
    If Len(sProblems) = 0 Then Exit Sub

    MsgBox GetText("MBX_USRWARNG_MSG_TEXT_INSTALLATIONPROBLEM") & vbNewLine & vbNewLine & _
           sProblems & vbNewLine & _
           Remedy() & vbNewLine & vbNewLine & _
           GetText("MBX_USRWARNG_MSG_TEXT_INSTALLATIONCONTINUES"), _
           vbExclamation, GetText("MBX_USRWARNG_MSG_TITL_INSTALLATIONPROBLEM")

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsInstallation.CheckAtStartup", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : On-demand verification : the startup check, then the SHA-256 of each library
'                   against the hash the build stamped into the add-in. Always answers, including
'                   when all is well
'-- Prerequisites : none
'-- Invoked       : mmodCustomRibbon>RCbCheckInstallation
'-- Args          : none
'-- N.B           : the hashes are taken only on libraries the check found sound - a missing or
'                   duplicated file has nothing meaningful to hash. The wait window covers the
'                   read and the pure-VBA SHA-256 ; the handler closes it before relaying
'----------------------------------------------------------
Public Sub VerifyInstallation()

    On Error GoTo ErrH:

Dim sProblems   As String
Dim sTitle      As String

    sTitle = GetText("MBX_USRWARNG_MSG_TITL_INSTALLATIONCHECK")

    RunDiscovery
    sProblems = InstallationProblems()

    If Len(sProblems) = 0 Then
        If Len(StampedValue(csSOURCESHASH_PROPERTY)) = 0 Or Len(StampedValue(csREFERENCESHASH_PROPERTY)) = 0 Then
            MsgBox GetText("MBX_USRWARNG_MSG_TEXT_INSTALLATIONNOHASH"), vbExclamation, sTitle
            Exit Sub
        End If
        ThisWorkbook.Maps.ShowOperationMessage GetText("MBX_USRWARNG_MSG_TEXT_INSTALLATIONCHECKING"), sTitle
        sProblems = HashProblem(peOBJ_MXTPES_LIBROLE_PRODUCT, csSOURCESHASH_PROPERTY) & _
                    HashProblem(peOBJ_MXTPES_LIBROLE_REFERENCE, csREFERENCESHASH_PROPERTY)
        ThisWorkbook.Maps.CloseOperationMessage
    End If

    If Len(sProblems) = 0 Then
        MsgBox GetText("MBX_USRWARNG_MSG_TEXT_INSTALLATIONSOUND"), vbInformation, sTitle
    Else
        MsgBox GetText("MBX_USRWARNG_MSG_TEXT_INSTALLATIONPROBLEM") & vbNewLine & vbNewLine & _
               sProblems & vbNewLine & _
               Remedy(), _
               vbExclamation, sTitle
    End If

    Exit Sub

ErrH:
    Dim lErrN As Long, sErrSrc As String, sErrDesc As String, lErrLine As Long
    lErrN = Err.Number: sErrSrc = Err.Source: sErrDesc = Err.Description: lErrLine = Erl
    On Error Resume Next: ThisWorkbook.Maps.CloseOperationMessage: On Error GoTo 0
    fmodErrors_RaiseError lErrN, sErrSrc, "mxMapsInstallation.VerifyInstallation", sErrDesc, lErrLine

End Sub

'----------------------------------------------------------
'-- Purpose       : Runs a fresh discovery, so the findings describe the disk as it is
'-- Prerequisites : none
'-- Invoked       : Me>CheckAtStartup, >VerifyInstallation
'-- Args          : none
'-- N.B           : a duplicate makes the discovery raise by contract ; here it is expected, and
'                   reported from the findings (InstallationProblems). Any other error is relayed
'                   untouched. The Resume Next covers the one call, and Err is captured on the
'                   very next line
'----------------------------------------------------------
Private Sub RunDiscovery()

    On Error GoTo ErrH:

Dim lErrN       As Long
Dim sErrSrc     As String
Dim sErrDesc    As String

    On Error Resume Next
    ThisWorkbook.Maps.MapsLibraries.Refresh
    lErrN = Err.Number: sErrSrc = Err.Source: sErrDesc = Err.Description
    On Error GoTo ErrH:

    Select Case lErrN
        Case 0, peERR_ERRHDL_CODENBR_LIBREFERENCEDUPLICATE, peERR_ERRHDL_CODENBR_LIBPRODUCTDUPLICATE
        Case Else
            fmodErrors_RaiseError lErrN, sErrSrc, "mxMapsInstallation.RunDiscovery", sErrDesc, 0
    End Select

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsInstallation.RunDiscovery", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : What is wrong with the two shipped libraries, one item per problem
'-- Prerequisites : Me>RunDiscovery has run
'-- Invoked       : Me>CheckAtStartup, >VerifyInstallation
'-- Args          : none
'-- Returns       : the items, each ending with a new line ; "" when the installation is sound
'----------------------------------------------------------
Private Function InstallationProblems() As String

    On Error GoTo ErrH:

    InstallationProblems = RoleProblem(peOBJ_MXTPES_LIBROLE_PRODUCT) & RoleProblem(peOBJ_MXTPES_LIBROLE_REFERENCE)

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsInstallation.InstallationProblems", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : What is wrong with the library of one role
'-- Prerequisites : Me>RunDiscovery has run
'-- Invoked       : Me>InstallationProblems
'-- Args          : eRole - PRODUCT or REFERENCE
'-- Returns       : one item, ending with a new line ; "" when the library is sound
'-- N.B           : the cases, in the order they are told apart :
'                   - several copies ;
'                   - none found, and why, from the expected file name : present but unreadable or of an
'                     unreadable role, present as a library of another role, or absent from every folder ;
'                   - one found but of another release (User build) ;
'                   - one found outside the libraries\ folder of the repository, or no repository (dev build).
'                   The file name is only used to explain : the marker alone says what a file is
'----------------------------------------------------------
Private Function RoleProblem(ByVal eRole As peOBJ_MXTPES_LIBROLES) As String

    On Error GoTo ErrH:

Dim cFound      As Collection
Dim oLibrary    As mxMapsLibrary
Dim eOtherRole  As Variant
Dim sFileName   As String
Dim sPath       As String
Dim sVersion    As String

    With ThisWorkbook.Maps.MapsLibraries

        Set cFound = .LibrariesOfRole(eRole)
        sFileName = .ExpectedFileName(eRole)

        Select Case cFound.Count

            Case Is > 1
                RoleProblem = csITEM_BULLET & sFileName & " " & GetText("MBX_USRWARNG_MSG_TEXT_LIBDUPLICATE") & _
                              vbNewLine & PathLines(cFound)

            Case 0
                sPath = FileNamedIn(.UnmarkedFiles, sFileName)
                If Len(sPath) = 0 Then sPath = FileNamedIn(.UnknownRoleFiles, sFileName)
                If Len(sPath) > 0 Then
                    RoleProblem = csITEM_BULLET & sFileName & " " & GetText("MBX_USRWARNG_MSG_TEXT_LIBNOTRECOGNIZED") & _
                                  vbNewLine & csLINE_INDENT & sPath & vbNewLine
                    Exit Function
                End If
                For Each eOtherRole In Array(peOBJ_MXTPES_LIBROLE_PRODUCT, peOBJ_MXTPES_LIBROLE_USER, peOBJ_MXTPES_LIBROLE_REFERENCE)
                    If eOtherRole <> eRole Then
                        For Each oLibrary In .LibrariesOfRole(eOtherRole)
                            If StrComp(oLibrary.FileName, sFileName, vbTextCompare) = 0 Then
                                RoleProblem = csITEM_BULLET & sFileName & " " & GetText("MBX_USRWARNG_MSG_TEXT_LIBOTHERROLE") & _
                                              vbNewLine & csLINE_INDENT & oLibrary.FullPath & vbNewLine
                                Exit Function
                            End If
                        Next oLibrary
                    End If
                Next eOtherRole
                RoleProblem = csITEM_BULLET & sFileName & " " & GetText("MBX_USRWARNG_MSG_TEXT_LIBNOTFOUND") & _
                              vbNewLine & PathLines(.SearchedFolders)

            Case 1
                If ThisWorkbook.IsDevBuild Then
                    If StrComp(cFound(1).Folder, .DevLibrariesFolder(), vbTextCompare) <> 0 Then _
                        RoleProblem = csITEM_BULLET & sFileName & " " & GetText("MBX_USRWARNG_MSG_TEXT_LIBOUTSIDEDEVFOLDER") & _
                                      vbNewLine & csLINE_INDENT & cFound(1).FullPath & vbNewLine
                    Exit Function
                End If
                sVersion = cFound(1).ReleaseVersion
                If sVersion = ThisWorkbook.MapeXlsmVersion() Then Exit Function
                If Len(sVersion) = 0 Then
                    RoleProblem = csITEM_BULLET & sFileName & " " & GetText("MBX_USRWARNG_MSG_TEXT_LIBVERSIONNONE")
                Else
                    RoleProblem = csITEM_BULLET & sFileName & " " & GetText("MBX_USRWARNG_MSG_TEXT_LIBVERSIONFOUND") & " " & sVersion
                End If
                RoleProblem = RoleProblem & GetText("MBX_USRWARNG_MSG_TEXT_LIBVERSIONADDIN") & " " & _
                              ThisWorkbook.MapeXlsmVersion() & vbNewLine & csLINE_INDENT & cFound(1).FullPath & vbNewLine

        End Select

    End With

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsInstallation.RoleProblem", Err.Description, Erl

End Function

'----------------------------------------------------------
Private Function Remedy() As String

    On Error GoTo ErrH:

Dim sLibraries  As String

    If ThisWorkbook.IsDevBuild Then
        sLibraries = ThisWorkbook.Maps.MapsLibraries.DevLibrariesFolder()
        If Len(sLibraries) = 0 Then
            Remedy = GetText("MBX_USRWARNG_MSG_TEXT_INSTALLATIONNOREPODEV") & vbNewLine & _
                     csLINE_INDENT & Left$(ThisWorkbook.Path, InStrRev(ThisWorkbook.Path, Application.PathSeparator))
        Else
            Remedy = GetText("MBX_USRWARNG_MSG_TEXT_INSTALLATIONREMEDYDEV") & vbNewLine & _
                     csLINE_INDENT & sLibraries
        End If
    Else
        Remedy = GetText("MBX_USRWARNG_MSG_TEXT_INSTALLATIONREMEDYPART1") & " " & ThisWorkbook.MapeXlsmVersion() & " " & _
                 GetText("MBX_USRWARNG_MSG_TEXT_INSTALLATIONREMEDYPART2") & vbNewLine & _
                 csLINE_INDENT & ThisWorkbook.Path
    End If

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsInstallation.Remedy", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Hashes the library of one role and compares it to the hash stamped at build
'-- Prerequisites : Me>RoleProblem answered "" for this role - exactly one library was found
'-- Invoked       : Me>VerifyInstallation
'-- Args          : eRole - PRODUCT or REFERENCE ; sProperty - the add-in property holding its hash
'-- Returns       : one item, ending with a new line ; "" when the hashes match
'-- N.B           : pure VBA (fmodCrypto_Sha256Hex), Mac included : slow on 20 MB, hence on demand
'                   only. Compared case-insensitively - the build writes lower case, the VBA hex
'                   need not match its case
'----------------------------------------------------------
Private Function HashProblem(ByVal eRole As peOBJ_MXTPES_LIBROLES, ByVal sProperty As String) As String

    On Error GoTo ErrH:

Dim oLibrary    As mxMapsLibrary
Dim abData()    As Byte

    Set oLibrary = ThisWorkbook.Maps.MapsLibraries.LibrariesOfRole(eRole)(1)
    abData = ReadFileBytes(oLibrary.FullPath)
    If StrComp(fmodCrypto_Sha256Hex(abData), StampedValue(sProperty), vbTextCompare) <> 0 Then _
        HashProblem = csITEM_BULLET & oLibrary.FileName & " " & GetText("MBX_USRWARNG_MSG_TEXT_LIBALTERED") & _
                      vbNewLine & csLINE_INDENT & oLibrary.FullPath & vbNewLine

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsInstallation.HashProblem", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : A custom document property of the add-in
'-- Prerequisites : none
'-- Invoked       : Me>VerifyInstallation, >HashProblem
'-- Args          : sProperty - the property name
'-- Returns       : its value ; "" when absent (an add-in built before the hashes were stamped)
'-- N.B           : a scan, not an indexed read under Resume Next - same reading as
'                   ThisWorkbook>IsDevBuild
'----------------------------------------------------------
Private Function StampedValue(ByVal sProperty As String) As String

    On Error GoTo ErrH:

Dim oProperty As Object

    For Each oProperty In ThisWorkbook.CustomDocumentProperties
        If oProperty.Name = sProperty Then
            StampedValue = CStr(oProperty.Value)
            Exit Function
        End If
    Next oProperty

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsInstallation.StampedValue", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : The first full path of a list that carries a given file name
'-- Prerequisites : none
'-- Invoked       : Me>RoleProblem
'-- Args          : cPaths - a Collection of full paths ; sFileName - the file name looked for
'-- Returns       : the full path ; "" when none carries it
'----------------------------------------------------------
Private Function FileNamedIn(ByVal cPaths As Collection, ByVal sFileName As String) As String

    On Error GoTo ErrH:

Dim vPath As Variant

    For Each vPath In cPaths
        If StrComp(FileOfPath(CStr(vPath)), sFileName, vbTextCompare) = 0 Then
            FileNamedIn = CStr(vPath)
            Exit Function
        End If
    Next vPath

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsInstallation.FileNamedIn", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Full paths, one indented line each
'-- Prerequisites : none
'-- Invoked       : Me>RoleProblem
'-- Args          : cItems - a Collection of mxMapsLibrary, or of full paths as strings
'-- Returns       : the lines, each ending with a new line
'----------------------------------------------------------
Private Function PathLines(ByVal cItems As Collection) As String

    On Error GoTo ErrH:

Dim vItem As Variant

    For Each vItem In cItems
        If IsObject(vItem) Then
            PathLines = PathLines & csLINE_INDENT & vItem.FullPath & vbNewLine
        Else
            PathLines = PathLines & csLINE_INDENT & CStr(vItem) & vbNewLine
        End If
    Next vItem

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsInstallation.PathLines", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Localized text, in the interface language
'-- Prerequisites : the interface language is set
'-- Invoked       : Me (every message)
'-- Args          : sStringID - the key
'-- Returns       : the text ; raises on a missing key (mxMapsLocalizer>GetText)
'----------------------------------------------------------
Private Function GetText(ByVal sStringID As String) As String

    On Error GoTo ErrH:

    GetText = ThisWorkbook.Maps.MapsLocalizer.GetText(sStringID)

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsInstallation.GetText", Err.Description, Erl

End Function
