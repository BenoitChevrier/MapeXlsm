VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "mxMapsLibraries"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = True
'******************************************************************************
' MapeXlsm project - (c) B. Chevrier
' SPDX-License-Identifier: LicenseRef-MapeXlsm-1.1
' Licensed under the MapeXlsm License 1.1
' https://mapexlsm.fr/licence
' Third-party notices : see the NOTICE file
'******************************************************************************

'------------------------------------------------------------------------------
'
' Class name    :   mxMapsLibraries
' Hierarchy     :   ThisWorkbook > mxMaps > mxMapsLibraries > mxMapsLibrary
' Purpose       :   The map-source libraries : finds them, enumerates them, resolves a sheet
'                   across them, and moves sheets in and out. One library is an mxMapsLibrary
'                   and knows its own identity ; this class knows where they are and which
'                   one answers.
' Depends on    :   mxMaps, mxMapsSheets, mxMapsLibrary, gpcDictionary
'
' N.B:
' Why libraries :   the map sources live in ordinary .xlsx workbooks beside the .xlam : replacing the
'                   add-in does not destroy them, and an import does not rewrite the add-in.
' Roles         :   PRODUCT is shipped with the add-in and replaced at each version.
'                   USER holds the user imports and is never touched by an update.
'                   REFERENCE is shipped too, but holds reference data, not sources : the maps taxonomy,
'                   the reference data and the code lists. No import ever targets it.
'                   The role says who may write : a user can only derive a copy of a shipped source into
'                   their own library. There may be several user libraries : the role is not an identity.
' Finding them  :   a folder registry (the default user library holds it, so it survives an
'                   add-in replacement) plus a file-name prefix that narrows the candidates ;
'                   the marker inside each candidate decides. Reading a marker opens nothing,
'                   so a ribbon refresh never opens a file.
' Identity      :   a source is (LibraryUID, CodeName) - a codename is unique within one
'                   workbook only. Two copies of a library share their UID, so the full
'                   identity a map backup stores is UID + folder + file name.
'
'------------------------------------------------------------------------------


'--------------------------------------
' Enumerations
'--------------------------------------
' Public Enum peOBJ_MXTPES_LIBROLES                                                          : library roles (who may write)
' Public Enum peOBJ_MXTPES_LIBSTNGS                                                       : user settings, kept in the default user library
'--------------------------------------

'--------------------------------------
' Properties
'--------------------------------------
'
' Count                                 Long                                Read-Only   : number of libraries found
' Item                                  mxMapsLibrary                       Read-Only   : by index or by UID (default member)
' NewEnum                               IUnknown                            Read-Only   : enumerator for For Each (hidden member)
' TargetRole                            peOBJ_MXTPES_LIBROLES                    Read-Write  : role a new or edited source goes to (session only)
' LibrariesVisible                      Boolean                             Read-Write  : shows / hides every library window for hand editing
' SearchedFolders                       Collection                          Read-Only   : the folders the last discovery searched
' UnmarkedFiles                         Collection                          Read-Only   : the prefixed files it rejected, no marker readable
' UnknownRoleFiles                      Collection                          Read-Only   : the prefixed files it rejected, role unreadable
'--------------------------------------

'--------------------------------------
' Methods
'--------------------------------------
'
' === Discovery ===
' Public  Refresh                       ()                                              : rebuilds the library list from the registered folders
' Private Discover                      ()                                              : scan the registered folder
' Private PathsOf                       (ByVal cLibraries As Collection) As String      : the paths of libraries, one per line
' Public  LibrariesOfRole               (ByVal eRole As peOBJ_MXTPES_LIBROLES) As Collection : the libraries of a role the last discovery found
' Public  ExpectedFileName              (ByVal eRole As peOBJ_MXTPES_LIBROLES) As String     : the file name a library of a role is expected to carry
' Public  RegisteredFolders             () As Collection                                : the folders searched, bootstrap ones included
' Public  UserRegisteredFolders         () As Variant                                   : the folders the user registered, as an array ; Empty when none
' Private RegistryEntries               () As Collection                                : the raw registry entries, read closed
' Public  RemoveRegisteredFolder        (ByVal sFolder As String) As Boolean            : forgets a registered folder ; its files are never touched
' Private AddFolderOnce                 (ByRef cFolders As Collection, _
'                                        ByRef oSeen As gpcDictionary, _
'                                        ByVal sFolder As String)                       : appends a folder once, separator normalised
' Private BootstrapUserFolder           () As String                                    : where the default user library is expected
' Public  DevLibrariesFolder            () As String                                    : where the dev build finds its shipped libraries : libraries\ of the repository beside the add-in ; "" when none or several
' Public  AddRegisteredFolder           (ByVal sFolder As String, _
'                                        [ByRef sConflicts As String]) As Boolean       : registers a folder ; False when already known or refused
' Private ShippedConflictsIn            (ByVal sFolder As String) As String             : the files of a folder that would duplicate a shipped library
'
' === User settings ===
' Public  ReadUserSetting               (ByVal eSetting As peOBJ_MXTPES_LIBSTNGS) _
'                                                       As String                       : a user setting, read without opening the library
' Public  SaveUserSetting               (ByVal eSetting As peOBJ_MXTPES_LIBSTNGS, _
'                                        ByVal sValue As String)                        : writes a user setting into the default user library
'
' === Library identification ===
' Public  LibraryByUID                  (ByVal sUID As String) As mxMapsLibrary         : the library carrying that UID ; Nothing when nowhere
' Public  LibraryByRole                 (ByVal eRole As peOBJ_MXTPES_LIBROLES, _
'                                        [ByVal bCreateIfMissing]) As mxMapsLibrary     : the first library of a role, for reads ; mints the default one when none
' Public  DefaultUserLibrary            () As mxMapsLibrary                             : the bootstrap user library, created when absent
' Private CreateLibrary                 (ByVal sFolder As String, _
'                                        ByVal sFileName As String, ByVal eRole _
'                                        As peOBJ_MXTPES_LIBROLES) As mxMapsLibrary          : mints an empty marked library file
' Public  LibraryOfSheet                (ByRef oSheet As Worksheet) As mxMapsLibrary    : the library a sheet lives in ; Nothing for the add-in
' Public  WriteTargetLibrary            ([ByVal eRole], [ByVal bCreateIfMissing]) _
'                                                                      As mxMapsLibrary : the library that receives a write ; USER = MySources, always
'
' === Lifecycle ===
' Public  OpenLibraries                 ([ByVal bOpenIfNeeded]) As Collection           : the open libraries, in resolution order (user, product)
' Public  SaveAllLibraries              ()                                              : persists every open library
' Public  CloseLibraries                ()                                              : saves what changed, then closes them all
' Public  ShowLibraryForEditing         ([ByVal sFullPath As String])                   : shows one user library and fronts it ; "" = the default one
' Public  HideLibraryAfterEditing       (ByVal oLibrary As mxMapsLibrary)               : hides a library shown for editing, offering to save first
' Public  WarnShippedLibraryShown       (ByVal wb As Workbook)                          : a shipped library the user shows : warns once that it is read-only
' Public  GuardShippedLibraryOnClose    (ByVal wb As Workbook) As Boolean               : closes a shipped library without saving ; True when wb is one
' Private ShippedLibraryOf              (ByVal wb As Workbook) As mxMapsLibrary         : the shipped read-only library a workbook is ; Nothing otherwise
'
' === Resolution ===
' Public  MakeMapSourceKey              (ByRef oSheet As Worksheet) As String           : the list key of a source : UID|folder|file|codename
' Public  MakeMapSourceGroupKey         (ByRef oSheet As Worksheet, _
'                                        ByVal sGrpsListCodeName As String, _
'                                        ByVal sGroupID As String) As String            : composite key of a sources group : source, list, group
' Public  GetMapSourceKeyComponents     (ByVal sKey As String, _
'                                        ByRef sLibraryUID As String, _
'                                        ByRef sFolder As String, _
'                                        ByRef sFileName As String, _
'                                        ByRef sCodeName As String)                     : splits it back into its four legs
' Public  SheetByKey                    (ByVal sLibraryUID As String, _
'                                        ByVal sCodeName As String) As Worksheet        : the sheet of that exact pair
' Public  SheetByFullKey                (ByVal sUID As String, ByVal sFolder As String, _
'                                        ByVal sFileName As String, _
'                                        ByVal sCodeName As String) As Worksheet        : resolves a stored identity - two regimes, UID or not
' Public  SheetByCodeName               (ByVal sCodeName As String) As Worksheet        : first match across the libraries
' Public  RequiredSheetByCodeName       (ByVal sCodeName As String, _
'                                        Optional ByVal eRequiredRole As peOBJ_MXTPES_LIBROLES) As Worksheet
'                                                                                       : same, but raises when nowhere - and when the library's role is not the one required
' Public  SheetByName                   (ByVal sSheetName As String) As Worksheet       : first match by tab name
' Public  SheetsOfTypeAcrossLibraries   (ByVal eSheetType _
'                                        As peOBJ_MTYPES_SHTTYPES, _
'                                        Optional ByVal bOpenIfNeeded _
'                                        As Boolean = True) As Collection               : every sheet of a type in libraries
' Public  SourceSheetNameOf             (ByVal sCodeName As String) As String           : visible name of a source, "" when unreachable
' Public  LibraryUIDOfSheet             (ByRef oSheet As Worksheet) As String           : UID of the library a sheet lives in
' Public  LibraryOf                     (ByRef oSheet As Worksheet) _
'                                                       As peOBJ_MXTPES_LIBROLES             : role of the library a sheet lives in ; 0 for the add-in
'
' === Moving sheets ===
' Public  MoveSheetToLibrary            (ByVal sVisibleName As String, _
'                                        [ByVal eRole As peOBJ_MXTPES_LIBROLES]) As String   : moves an authored sheet in ; returns its final codename
' Public  CopySheetToActiveWorkbook     (ByVal oSourceSheet As Worksheet) As Worksheet  : spawns a working copy, its codename free in every library
' Public  NewCodeName                   (ByVal sPrefix As String, _
'                                        ByRef oWbk As Workbook) As String              : a codename free in a workbook and in every library
'
'--------------------------------------

Option Explicit

'---- Class properties variables
Private cpTargetRole        As peOBJ_MXTPES_LIBROLES
Private cpSearchedFolders   As Collection       'of String, trailing separator included
Private cpUnmarkedFiles     As Collection       'of String, full paths
Private cpUnknownRoleFiles  As Collection       'of String, full paths

'---- Class variables
'     Librairies collection
Private ciLibraries         As Collection       'of mxMapsLibrary, USER then PRODUCT then REFERENCE
'     the findings of the last discovery, kept even when it raised on a duplicate
Private ciUserFound         As Collection       'of mxMapsLibrary
Private ciProductFound      As Collection       'of mxMapsLibrary
Private ciReferenceFound    As Collection       'of mxMapsLibrary
'     the shipped libraries the user was warned about since they were shown - cleared at their close
Private cdctShownWarned     As gpcDictionary    'key : lower-case full path
'     reentrance guard of Discover : an open in ReadRange's fallback runs ribbon callbacks, which
'     EnableEvents does not silence, and one of them may ask for the library list mid-scan
Private cbDiscovering       As Boolean

'---- Class constants
'     Default file names : the only naming convention left - the bootstrap user library, and the
'     two files shipped with the add-in, named to the user when they are missing (ExpectedFileName).
'     Every library is still found by prefix + marker, under any name
Private Const csFILENAME_PRODUCT    As String = "MapeXlsm_Sources.xlsx"     'deliberate twin of xdevBuildAddIn.csSOURCES_XLSX (self-contained build module)
Private Const csFILENAME_REFERENCE  As String = "MapeXlsm_References.xlsx"  'deliberate twin of xdevBuildAddIn.csREFERENCES_XLSX
Private Const csFILENAME_USER       As String = "MapeXlsm_MySources.xlsx"
'     Candidate filter when scanning a folder : narrows what is probed, never decides. A
'     prefixed file without a marker is not a library ; the marker alone is the authority
Private Const csLIBFILE_PREFIX      As String = "MapeXlsm_"
Private Const csLIBFILE_EXT         As String = ".xlsx"
'     The dev build reads its shipped libraries in the repository beside the add-in's folder, found
'     by these two subfolders. Twins of xdevBuildAddIn.csDIR_ADDIN and .csDIR_LIBRARIES
Private Const csDEV_ADDIN           As String = "addin"
Private Const csDEV_LIBRARIES       As String = "libraries"
'     Marker layout, twinned with mxMapsLibrary : a Public Const of a class module is not
'     reachable from outside it (unlike a Public Enum), so both modules that read the
'     marker hold their own copy. Any change here must be mirrored there
Private Const csLIBTECH_SHEET       As String = "MxLibTech"
Private Const clLIBTECH_ROW_FOLDER1 As Long = 10
'     hard ceiling on the folder registry : an unbounded Do would spin forever on a stray
'     value, and this runs from the app-event handlers
Private Const clLIBTECH_MAX_FOLDERS As Long = 15


'----------------------------------------------------------
' Publc enumerations
'----------------------------------------------------------

'---- Class enums
'     Role, not identity : there may be several libraries of role USER. What identifies a
'     library is its UID, in its own marker sheet
Public Enum peOBJ_MXTPES_LIBROLES
    peOBJ_MXTPES_LIBROLE_PRODUCT = 1     'shipped with the add-in, replaced at each version
    peOBJ_MXTPES_LIBROLE_USER            'the user own libraries, never overwritten by an update
    peOBJ_MXTPES_LIBROLE_REFERENCE       'shipped with the add-in, reference data (taxonomy, code spaces, code lists), read-only
End Enum

'     User settings : durable choices of the user, kept in the default user library because the
'     .xlam is replaced at every version. The value of a member is its MxLibTech row : rows 1-3
'     hold the marker, 10+ the folder registry
Public Enum peOBJ_MXTPES_LIBSTNGS
    peOBJ_MXTPES_LIBSTNG_LANGUAGEID = 5       'interface language (LCID) ; empty = follow the Office UI
    peOBJ_MXTPES_LIBSTNG_LASTIMPORTFOLDER     'folder of the last file picked in an import dialog, separator kept
    peOBJ_MXTPES_LIBSTNG_SHOWPRODUCTMENTION   'licensee only : "Made with MapeXlsm" on the credits box ; empty = shown
    peOBJ_MXTPES_LIBSTNG_PROTECTMAPSHEETS     'licensee only : protect map sheets at save ; empty = protected
End Enum

'----------------------------------------------------------
' Properties
'----------------------------------------------------------

Public Property Get Count() As Long
    If ciLibraries.Count = 0 Then Discover
    Count = ciLibraries.Count
End Property

Public Property Get Item(ByVal vIndexOrUID As Variant) As mxMapsLibrary
Attribute Item.VB_UserMemId = 0

    On Error GoTo ErrH:

Dim oLibrary As mxMapsLibrary

    If ciLibraries.Count = 0 Then Discover

    If IsNumeric(vIndexOrUID) Then
        If CLng(vIndexOrUID) >= 1 And CLng(vIndexOrUID) <= ciLibraries.Count Then _
            Set Item = ciLibraries(CLng(vIndexOrUID))
        Exit Property
    End If

    For Each oLibrary In ciLibraries
        If StrComp(oLibrary.UID, CStr(vIndexOrUID), vbTextCompare) = 0 Then
            Set Item = oLibrary
            Exit Property
        End If
    Next oLibrary

    Exit Property

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsLibraries.Item", Err.Description, Erl

End Property

Public Property Get NewEnum() As IUnknown
Attribute NewEnum.VB_UserMemId = -4
    If ciLibraries.Count = 0 Then Discover
    Set NewEnum = ciLibraries.[_NewEnum]
End Property

'----------------------------------------------------------
'-- Purpose       : The role a new or edited source is written to
'-- Prerequisites : none
'-- Invoked       : Me>CopySheetToActiveWorkbook, >MoveSheetToLibrary ;
'                   mxMapSourceSheet>FinalizeMapSource ;
'                   mxMapsTranslationAuthoring>CreateTranslationMatrix ;
'                   xdevImportSVG>SetTargetLibraryToProduct, >SetTargetLibraryToUser
'-- Returns       : USER unless a dev flow raised it to PRODUCT
'-- N.B           : a session mode, deliberately not persisted : a dev raises it around his
'                   work and it falls back to USER at the next start, so no one ships to the
'                   product library by accident
'----------------------------------------------------------
Public Property Let TargetRole(ByVal eRole As peOBJ_MXTPES_LIBROLES)
    cpTargetRole = eRole
End Property

Public Property Get TargetRole() As peOBJ_MXTPES_LIBROLES 'returns USER unless a dev flow raised it to PRODUCT
    If cpTargetRole = 0 Then cpTargetRole = peOBJ_MXTPES_LIBROLE_USER
    TargetRole = cpTargetRole
End Property

'----------------------------------------------------------
'-- Purpose       : Shows or hides every library window, for hand inspection and editing
'-- Prerequisites : none
'-- Invoked       : mmodCustomRibbon>RCbToggleLibraries, >RCbToggleLibrariesGetPressed
'-- Args          : bVisible - True shows them all (opening them if needed), False hides them
'-- N.B           : each library handles its own Saved flag - toggling a window marks a
'                   workbook dirty, and Excel would then offer to save a file nobody touched
'----------------------------------------------------------
Public Property Let LibrariesVisible(ByVal bVisible As Boolean)

    On Error GoTo ErrH:

Dim oLibrary As mxMapsLibrary

    If ciLibraries.Count = 0 Then Discover

    For Each oLibrary In ciLibraries
        If bVisible Or oLibrary.IsOpen Then oLibrary.Visible = bVisible
    Next oLibrary

    Exit Property

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsLibraries.LibrariesVisible", Err.Description, Erl

End Property

'----------------------------------------------------------
'-- Purpose       : True as soon as one library window is showing
'-- Prerequisites : none
'-- Invoked       : mmodCustomRibbon>RCbToggleLibraries, >RCbToggleLibrariesGetPressed
'-- Returns       : the toggle pressed state
'-- N.B           : never opens a library just to answer - a closed one is not visible
'----------------------------------------------------------
Public Property Get LibrariesVisible() As Boolean

    On Error GoTo ErrH:

Dim oLibrary As mxMapsLibrary

    If ciLibraries.Count = 0 Then Discover

    For Each oLibrary In ciLibraries
        If oLibrary.IsOpen Then
            If oLibrary.Visible Then
                LibrariesVisible = True
                Exit Property
            End If
        End If
    Next oLibrary

    Exit Property

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsLibraries.LibrariesVisible", Err.Description, Erl

End Property

''''''''''''''
' SearchedFolders
''''''''''''''
'-- N.B : the findings of the last discovery, for mxMapsInstallation to report ; empty when no discovery ran
Public Property Get SearchedFolders() As Collection
    If cpSearchedFolders Is Nothing Then Set cpSearchedFolders = New Collection
    Set SearchedFolders = cpSearchedFolders
End Property

''''''''''''''
' UnmarkedFiles
''''''''''''''
Public Property Get UnmarkedFiles() As Collection
    If cpUnmarkedFiles Is Nothing Then Set cpUnmarkedFiles = New Collection
    Set UnmarkedFiles = cpUnmarkedFiles
End Property

''''''''''''''
' UnknownRoleFiles
''''''''''''''
Public Property Get UnknownRoleFiles() As Collection
    If cpUnknownRoleFiles Is Nothing Then Set cpUnknownRoleFiles = New Collection
    Set UnknownRoleFiles = cpUnknownRoleFiles
End Property


'----------------------------------------------------------
' Methods
'----------------------------------------------------------


'--------------------------
' Discovery
'--------------------------

'----------------------------------------------------------
'-- Purpose       : Rebuilds the library list from the registered folders
'-- Prerequisites : none
'-- Invoked       : Me>AddRegisteredFolder, >CreateLibrary ; mxMapsInstallation>RunDiscovery
'-- Args          : none
'----------------------------------------------------------
Public Sub Refresh()
    
    On Error GoTo ErrH:
    
    Set ciLibraries = New Collection
    Discover
    ThisWorkbook.Maps.MapsSourcesSearch.Invalidate

    Exit Sub
    
ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsLibraries.Refresh", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Scans the registered folders and builds the library list
'-- Prerequisites : none
'-- Invoked       : Me (12 procedures)
'-- Args          : none
'-- N.B           : the prefix filters the candidates, the marker decides. A prefixed file without a UID,
'                   or whose role cannot be read, is not a library : it is kept among the findings, for
'                   mxMapsInstallation to report. Probing a candidate opens nothing
'-- N.B           : Dir$ is not reentrant : the file names of a folder are collected first, then probed,
'                   because the fallback path of ReadCell calls Dir$ too
'-- N.B           : the order USER, PRODUCT, REFERENCE is the resolution order of every resolver. The
'                   findings are filled before the duplicate guards raise : a check can still read them
'----------------------------------------------------------
Private Sub Discover()

    On Error GoTo ErrH:

Dim cNames      As Collection
Dim oLibrary    As mxMapsLibrary
Dim vFolder     As Variant
Dim vName       As Variant
Dim sFile       As String

    '-- a nested call answers with the list as it stands : rebuilding it here would wipe the findings
    '   the outer scan is filling
    If cbDiscovering Then Exit Sub
    cbDiscovering = True

    Set ciLibraries = New Collection
    Set cpSearchedFolders = New Collection
    Set cpUnmarkedFiles = New Collection
    Set cpUnknownRoleFiles = New Collection
    Set ciUserFound = New Collection
    Set ciProductFound = New Collection
    Set ciReferenceFound = New Collection

    For Each vFolder In Me.RegisteredFolders()

        cpSearchedFolders.Add CStr(vFolder)

        Set cNames = New Collection
        sFile = Dir$(CStr(vFolder) & csLIBFILE_PREFIX & "*" & csLIBFILE_EXT)
        Do While Len(sFile) > 0
            cNames.Add sFile
            sFile = Dir$()
        Loop

        For Each vName In cNames
            Set oLibrary = New mxMapsLibrary
            If oLibrary.InitFromFile(CStr(vFolder), CStr(vName)) Then
                Select Case oLibrary.Role
                    Case peOBJ_MXTPES_LIBROLE_PRODUCT:   ciProductFound.Add oLibrary
                    Case peOBJ_MXTPES_LIBROLE_REFERENCE: ciReferenceFound.Add oLibrary
                    Case peOBJ_MXTPES_LIBROLE_USER:      ciUserFound.Add oLibrary
                    Case Else:                      cpUnknownRoleFiles.Add oLibrary.FullPath
                End Select
            Else
                cpUnmarkedFiles.Add CStr(vFolder) & CStr(vName)
            End If
        Next vName

    Next vFolder

'---- One reference library and one product library, and only one of each. The resolvers take the
'     first match in the order built just below, so a second one would be shadowed without a word -
'     and a second product library would capture the product imports. The likely way to get two is
'     a rename, or an update extracted next to the old files : the prefix scan finds both, and the
'     marker gives both the same role (csLIBFILE_PREFIX filters the candidates, the marker decides)
    If ciReferenceFound.Count > 1 Then _
        Err.Raise peERR_ERRHDL_CODENBR_LIBREFERENCEDUPLICATE, "mxMapsLibraries.Discover", _
            "Several reference libraries were found, exactly one is expected :" & PathsOf(ciReferenceFound)
    If ciProductFound.Count > 1 Then _
        Err.Raise peERR_ERRHDL_CODENBR_LIBPRODUCTDUPLICATE, "mxMapsLibraries.Discover", _
            "Several product libraries were found, exactly one is expected :" & PathsOf(ciProductFound)

    For Each oLibrary In ciUserFound: ciLibraries.Add oLibrary: Next oLibrary
    For Each oLibrary In ciProductFound: ciLibraries.Add oLibrary: Next oLibrary
    For Each oLibrary In ciReferenceFound: ciLibraries.Add oLibrary: Next oLibrary

    cbDiscovering = False
    Exit Sub

ErrH:
    cbDiscovering = False
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsLibraries.Discover", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : The full paths of a collection of libraries, one per line
'-- Prerequisites : none
'-- Invoked       : Me>Discover
'-- Args          : cLibraries - a Collection of mxMapsLibrary
'-- Returns       : the paths, each on a new line after a dash
'----------------------------------------------------------
Private Function PathsOf(ByVal cLibraries As Collection) As String

    On Error GoTo ErrH:

Dim oLibrary As mxMapsLibrary

    For Each oLibrary In cLibraries
        PathsOf = PathsOf & vbNewLine & "- " & oLibrary.FullPath
    Next oLibrary

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsLibraries.PathsOf", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : The libraries of one role that the last discovery found
'-- Prerequisites : a discovery has run (Refresh, or any request that needs the list)
'-- Invoked       : mxMapsInstallation>CheckAtStartup
'-- Args          : eRole - PRODUCT, USER or REFERENCE
'-- Returns       : a Collection of mxMapsLibrary ; empty when none, or when no discovery ran
'-- N.B           : read from the findings, not from the library list : when a duplicate made the
'                   discovery raise, the list stays empty but the findings hold both copies
'----------------------------------------------------------
Public Function LibrariesOfRole(ByVal eRole As peOBJ_MXTPES_LIBROLES) As Collection

    On Error GoTo ErrH:

    Select Case eRole
        Case peOBJ_MXTPES_LIBROLE_PRODUCT:   Set LibrariesOfRole = ciProductFound
        Case peOBJ_MXTPES_LIBROLE_REFERENCE: Set LibrariesOfRole = ciReferenceFound
        Case peOBJ_MXTPES_LIBROLE_USER:      Set LibrariesOfRole = ciUserFound
        Case Else
            Err.Raise peERR_ERRHDL_CODENBR_LIBROLEUNKNOWN, "mxMapsLibraries.LibrariesOfRole", _
                "Unknown library role : " & eRole
    End Select
    If LibrariesOfRole Is Nothing Then Set LibrariesOfRole = New Collection

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsLibraries.LibrariesOfRole", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : The file name a library of a role is expected to carry : shipped with the
'                   add-in for PRODUCT and REFERENCE, minted beside it for USER
'-- Prerequisites : none
'-- Invoked       : mxMapsInstallation>CheckAtStartup
'-- Args          : eRole - PRODUCT, USER or REFERENCE
'-- Returns       : the file name
'-- N.B           : a name to show the user, never an identity - the marker alone decides what a
'                   file is (see Discover)
'----------------------------------------------------------
Public Function ExpectedFileName(ByVal eRole As peOBJ_MXTPES_LIBROLES) As String

    On Error GoTo ErrH:

    Select Case eRole
        Case peOBJ_MXTPES_LIBROLE_PRODUCT:   ExpectedFileName = csFILENAME_PRODUCT
        Case peOBJ_MXTPES_LIBROLE_REFERENCE: ExpectedFileName = csFILENAME_REFERENCE
        Case peOBJ_MXTPES_LIBROLE_USER:      ExpectedFileName = csFILENAME_USER
        Case Else
            Err.Raise peERR_ERRHDL_CODENBR_LIBROLEUNKNOWN, "mxMapsLibraries.ExpectedFileName", _
                "Unknown library role : " & eRole
    End Select

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsLibraries.ExpectedFileName", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : The folders where libraries are looked for
'-- Prerequisites : none
'-- Invoked       : Me>AddRegisteredFolder, >Discover
'-- Args          : none
'-- Returns       : a Collection of folder paths, trailing separator included
'-- N.B           : two folders are always in : the add-in's own, for the shipped libraries, and the one of
'                   the default user library (BootstrapUserFolder).
'                   The dev build also searches the libraries\ folder of its repository (DevLibrariesFolder).
'                   The registry holds only what the user added, and it lives in that library
'                   because the .xlam is replaced at every version.
'                   Read without opening that library
'----------------------------------------------------------
Public Function RegisteredFolders() As Collection

    On Error GoTo ErrH:

Dim oSeen       As gpcDictionary
Dim vFolder     As Variant

    Set RegisteredFolders = New Collection
    Set oSeen = New gpcDictionary

    AddFolderOnce RegisteredFolders, oSeen, ThisWorkbook.Path
    AddFolderOnce RegisteredFolders, oSeen, BootstrapUserFolder()
    If ThisWorkbook.IsDevBuild Then AddFolderOnce RegisteredFolders, oSeen, Me.DevLibrariesFolder()
    For Each vFolder In RegistryEntries()
        AddFolderOnce RegisteredFolders, oSeen, CStr(vFolder)
    Next vFolder

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsLibraries.RegisteredFolders", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : The folders the user registered, the add-in own folder excluded - the ones a
'                   user may remove
'-- Prerequisites : none
'-- Invoked       : ufMapeXlsmObjects>UserForm_Activate ; mmodCustomRibbon>RCbRemoveLibraryFolderContent
'-- Args          : none
'-- Returns       : a 0-based array of paths, trailing separator included ; Empty when none
'-- N.B           : read without opening the user library, like RegisteredFolders
'----------------------------------------------------------
Public Function UserRegisteredFolders() As Variant

    On Error GoTo ErrH:

Dim cEntries    As Collection
Dim asFolders() As String
Dim vFolder     As Variant
Dim lIndex      As Long

    Set cEntries = RegistryEntries()
    If cEntries.Count = 0 Then Exit Function

    ReDim asFolders(0 To cEntries.Count - 1)
    For Each vFolder In cEntries
        asFolders(lIndex) = CStr(vFolder)
        lIndex = lIndex + 1
    Next vFolder
    UserRegisteredFolders = asFolders

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsLibraries.UserRegisteredFolders", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : The raw entries of the folder registry of the default user library
'-- Prerequisites : none
'-- Invoked       : Me>RegisteredFolders, >UserRegisteredFolders
'-- Args          : none
'-- Returns       : a Collection of paths, trailing separator normalized, duplicates dropped ;
'                   empty when the library does not exist yet
'-- N.B           : one read for the whole slice, blanks dropped (RemoveRegisteredFolder leaves gaps), and
'                   nothing is opened
'----------------------------------------------------------
Private Function RegistryEntries() As Collection

    On Error GoTo ErrH:

Dim oDefault    As mxMapsLibrary
Dim oSeen       As gpcDictionary
Dim sRegistry   As String
Dim vFolder     As Variant

    Set RegistryEntries = New Collection
    Set oSeen = New gpcDictionary

    Set oDefault = New mxMapsLibrary
    If Not oDefault.InitFromFile(BootstrapUserFolder(), csFILENAME_USER) Then Exit Function

    sRegistry = oDefault.ReadRange(csLIBTECH_SHEET, clLIBTECH_ROW_FOLDER1, _
                                   clLIBTECH_ROW_FOLDER1 + clLIBTECH_MAX_FOLDERS - 1, 1, True)
    If Len(sRegistry) = 0 Then Exit Function
    For Each vFolder In Split(sRegistry, ThisWorkbook.PROJECTFIELDSPLITTER)
        AddFolderOnce RegistryEntries, oSeen, Trim$(CStr(vFolder))
    Next vFolder

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsLibraries.RegistryEntries", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Removes a folder from the registry : its libraries are not looked for any more
'-- Prerequisites : none
'-- Invoked       : mmodCustomRibbon>RCbRemoveLibraryFolder
'-- Args          : sFolder - the folder to remove
'-- Returns       : True when removed, False when it was not registered
'-- N.B           : the files themselves are never touched. Every entry of that folder is cleared, a
'                   registry edited by hand may hold it twice. The add-in's own folder and the one of the
'                   default user library are not in the registry and cannot be removed
'-- N.B           : no discovery runs before the write, so this works on an installation the discovery
'                   raises on : it is the way out of a folder holding a second shipped library
'----------------------------------------------------------
Public Function RemoveRegisteredFolder(ByVal sFolder As String) As Boolean

    On Error GoTo ErrH:

Dim oDefault    As mxMapsLibrary
Dim oSheet      As Worksheet
Dim sEntry      As String
Dim lRow        As Long
Dim bFound      As Boolean

    If Len(Trim$(sFolder)) = 0 Then Exit Function
    If Right$(sFolder, 1) <> Application.PathSeparator Then sFolder = sFolder & Application.PathSeparator

    Set oDefault = New mxMapsLibrary
    If Not oDefault.InitFromFile(BootstrapUserFolder(), csFILENAME_USER) Then Exit Function
    Set oSheet = oDefault.Workbook.Worksheets(csLIBTECH_SHEET)

    For lRow = clLIBTECH_ROW_FOLDER1 To clLIBTECH_ROW_FOLDER1 + clLIBTECH_MAX_FOLDERS - 1
        sEntry = Trim$(CStr(oSheet.Cells(lRow, 1).Value2))
        If Len(sEntry) > 0 Then
            If Right$(sEntry, 1) <> Application.PathSeparator Then sEntry = sEntry & Application.PathSeparator
            If StrComp(sEntry, sFolder, vbTextCompare) = 0 Then
                oSheet.Cells(lRow, 1).ClearContents
                bFound = True
            End If
        End If
    Next lRow
    If Not bFound Then Exit Function

    oDefault.SaveLibrary
    Me.Refresh
    RemoveRegisteredFolder = True

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsLibraries.RemoveRegisteredFolder", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Appends a folder to a list, once, separator normalised
'-- Prerequisites : none
'-- Invoked       : Me>RegisteredFolders
'-- Args          : cFolders / oSeen - the list and its index ; sFolder - the candidate
'----------------------------------------------------------
Private Sub AddFolderOnce( _
    ByRef cFolders As Collection, ByRef oSeen As gpcDictionary, ByVal sFolder As String)

    If Len(Trim$(sFolder)) = 0 Then Exit Sub
    If Right$(sFolder, 1) <> Application.PathSeparator Then sFolder = sFolder & Application.PathSeparator
    If oSeen.Exists(LCase$(sFolder)) Then Exit Sub

    oSeen.Add LCase$(sFolder), True
    cFolders.Add sFolder

End Sub

'----------------------------------------------------------
'-- Purpose       : Where the default user library is expected to sit
'-- Prerequisites : none
'-- Invoked       : Me>DefaultUserLibrary, >LibraryByRole, >ReadUserSetting, >RegisteredFolders
'-- Args          : none
'-- Returns       : a folder, trailing separator included
'-- N.B           : the one place a convention still rules : the default user library holds the
'                   folder registry and the user settings, so it cannot be found through them.
'                   User build : the user's own folder (fmodFilesFunctions>GetPersonalDir), beside the
'                   licence. Dev build, and a platform without such a folder : beside the add-in
'-- N.B           : the folder may not exist yet : CreateLibrary makes it
'----------------------------------------------------------
Private Function BootstrapUserFolder() As String

    On Error GoTo ErrH:

    If Not ThisWorkbook.IsDevBuild Then BootstrapUserFolder = fmodFilesFunctions.GetPersonalDir()
    If Len(BootstrapUserFolder) = 0 Then BootstrapUserFolder = ThisWorkbook.Path & Application.PathSeparator

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsLibraries.BootstrapUserFolder", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Where the dev build finds its shipped libraries : libraries\ of the repository
'                   beside the add-in's folder - the one sibling folder holding addin\ and libraries\,
'                   whatever its name
'-- Prerequisites : none
'-- Invoked       : Me>RegisteredFolders ; mxMapsInstallation>RoleProblem, >Remedy
'-- Args          : none
'-- Returns       : a folder, trailing separator included ; "" when no repository sits there, or several
'-- N.B           : "" is reported by mxMapsInstallation, not raised : the add-in must open for the dev
'                   to read why. Deliberate twin of xdevBuildAddIn.RepoBesideWorkbench, which raises.
'                   FileSystemObject, not Dir$ : the discovery runs Dir$ loops that a nested Dir$
'                   would reset ; FileSystemObject is Windows-only, as the dev tooling is
'----------------------------------------------------------
Public Function DevLibrariesFolder() As String

    On Error GoTo ErrH:

Dim oFso        As Object
Dim oFolder     As Object
Dim sSeparator  As String
Dim sFound      As String
Dim lCount      As Long

    sSeparator = Application.PathSeparator
    Set oFso = CreateObject("Scripting.FileSystemObject")
    For Each oFolder In oFso.GetFolder(oFso.GetParentFolderName(ThisWorkbook.Path)).SubFolders
        If oFso.FolderExists(oFolder.Path & sSeparator & csDEV_ADDIN) _
           And oFso.FolderExists(oFolder.Path & sSeparator & csDEV_LIBRARIES) Then
            lCount = lCount + 1
            sFound = oFolder.Path & sSeparator & csDEV_LIBRARIES & sSeparator
        End If
    Next oFolder

    If lCount = 1 Then DevLibrariesFolder = sFound

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsLibraries.DevLibrariesFolder", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Registers a folder where libraries are to be looked for
'-- Prerequisites : the folder exists
'-- Invoked       : mmodCustomRibbon>RCbAddLibraryFolder
'-- Args          : sFolder    - the folder to add
'                   sConflicts - ou : the files of that folder that would duplicate a shipped
'                                library, one per line ; "" when none
'-- Returns       : True when added ; False when already registered, or when refused - sConflicts
'                   then says why
'-- N.B           : written into the default user library, never into Tech : the .xlam is replaced at
'                   every version. The library is opened, this is a write
'-- N.B           : a folder holding a second copy of a shipped library is refused before anything is
'                   written : once registered, it would make every discovery raise. The caller tells the
'                   user which files collide
'----------------------------------------------------------
Public Function AddRegisteredFolder(ByVal sFolder As String, Optional ByRef sConflicts As String) As Boolean

    On Error GoTo ErrH:

Dim oDefault    As mxMapsLibrary
Dim oSheet      As Worksheet
Dim vFolder     As Variant
Dim lRow        As Long

    sConflicts = vbNullString

    If Len(Trim$(sFolder)) = 0 Then Exit Function
    If Right$(sFolder, 1) <> Application.PathSeparator Then sFolder = sFolder & Application.PathSeparator
    If Len(Dir$(sFolder, vbDirectory)) = 0 Then _
        Err.Raise peERR_ERRHDL_CODENBR_LIBFOLDERNOTFOUND, "mxMapsLibraries.AddRegisteredFolder", _
            "Folder not found : " & sFolder

    For Each vFolder In Me.RegisteredFolders()
        If StrComp(CStr(vFolder), sFolder, vbTextCompare) = 0 Then Exit Function
    Next vFolder

    sConflicts = ShippedConflictsIn(sFolder)
    If Len(sConflicts) > 0 Then Exit Function

    Set oDefault = Me.DefaultUserLibrary()
    If oDefault Is Nothing Then Exit Function
    Set oSheet = oDefault.Workbook.Worksheets(csLIBTECH_SHEET)

    For lRow = clLIBTECH_ROW_FOLDER1 To clLIBTECH_ROW_FOLDER1 + clLIBTECH_MAX_FOLDERS - 1
        If Len(CStr(oSheet.Cells(lRow, 1).Value2)) = 0 Then Exit For
    Next lRow
    If lRow > clLIBTECH_ROW_FOLDER1 + clLIBTECH_MAX_FOLDERS - 1 Then _
        Err.Raise peERR_ERRHDL_CODENBR_LIBFOLDERNOTFOUND, "mxMapsLibraries.AddRegisteredFolder", _
            "The folder registry is full (" & clLIBTECH_MAX_FOLDERS & " entries)."

    oSheet.Cells(lRow, 1).Value = sFolder
    oDefault.SaveLibrary

    Me.Refresh
    AddRegisteredFolder = True

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsLibraries.AddRegisteredFolder", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : The files of a folder that would duplicate a shipped library once the folder
'                   is registered
'-- Prerequisites : the folder exists, trailing separator included
'-- Invoked       : Me>AddRegisteredFolder
'-- Args          : sFolder - the candidate folder
'-- Returns       : their full paths, each on a new line after a dash ; "" when none
'-- N.B           : same reading as Discover - prefix filters, marker decides, names collected
'                   before being probed (Dir$ is not reentrant) - but on one folder and without
'                   touching the list. Counted against the libraries the last discovery found :
'                   a PRODUCT or a REFERENCE library there collides as soon as one is already
'                   known, and two in the folder itself collide with each other
'----------------------------------------------------------
Private Function ShippedConflictsIn(ByVal sFolder As String) As String

    On Error GoTo ErrH:

Dim cNames      As Collection
Dim oLibrary    As mxMapsLibrary
Dim vName       As Variant
Dim sFile       As String
Dim lProduct    As Long
Dim lReference  As Long

    If ciLibraries.Count = 0 Then Discover
    lProduct = Me.LibrariesOfRole(peOBJ_MXTPES_LIBROLE_PRODUCT).Count
    lReference = Me.LibrariesOfRole(peOBJ_MXTPES_LIBROLE_REFERENCE).Count

    Set cNames = New Collection
    sFile = Dir$(sFolder & csLIBFILE_PREFIX & "*" & csLIBFILE_EXT)
    Do While Len(sFile) > 0
        cNames.Add sFile
        sFile = Dir$()
    Loop

    For Each vName In cNames
        Set oLibrary = New mxMapsLibrary
        If oLibrary.InitFromFile(sFolder, CStr(vName)) Then
            Select Case oLibrary.Role
                Case peOBJ_MXTPES_LIBROLE_PRODUCT
                    lProduct = lProduct + 1
                    If lProduct > 1 Then ShippedConflictsIn = ShippedConflictsIn & vbNewLine & "- " & oLibrary.FullPath
                Case peOBJ_MXTPES_LIBROLE_REFERENCE
                    lReference = lReference + 1
                    If lReference > 1 Then ShippedConflictsIn = ShippedConflictsIn & vbNewLine & "- " & oLibrary.FullPath
            End Select
        End If
    Next vName

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsLibraries.ShippedConflictsIn", Err.Description, Erl

End Function

'--------------------------
' User settings
'--------------------------

'----------------------------------------------------------
'-- Purpose       : A user setting, read from the default user library without opening it
'-- Prerequisites : none
'-- Invoked       : ThisWorkbook>InitMapsLanguage
'-- Args          : eSetting - which setting
'-- Returns       : the value ; "" when unset, or when the library does not exist yet
'-- N.B           : runs at add-in opening and at every model rebuild : it must neither create the library
'                   nor open it, hence ReadCell with bAllowOpen:=False. Where Excel 4.0 macros are
'                   blocked, a closed library answers "" and the Office language applies
'----------------------------------------------------------
Public Function ReadUserSetting(ByVal eSetting As peOBJ_MXTPES_LIBSTNGS) As String

    On Error GoTo ErrH:

Dim oDefault As mxMapsLibrary

    Set oDefault = New mxMapsLibrary
    If Not oDefault.InitFromFile(BootstrapUserFolder(), csFILENAME_USER) Then Exit Function

    ReadUserSetting = CStr(oDefault.ReadCell(csLIBTECH_SHEET, eSetting, 1, False))

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsLibraries.ReadUserSetting", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Writes a user setting into the default user library, and saves it
'-- Prerequisites : none
'-- Invoked       : mmodCustomRibbon>RCbMxLanguage ; mxMapsLicence>ShowsProductMention, >MapsMustBeProtected (Let)
'-- Args          : eSetting - which setting ; sValue - the value
'-- N.B           : mints the library when absent, like AddRegisteredFolder : a user choice has no
'                   other durable home. Opening is unavoidable - this is a write, not a probe - and
'                   the library stays open hidden until the libraries close. A read-only library
'                   is loud : SaveLibrary raises
'-- N.B           : the cell is formatted Text before the write : Excel would otherwise turn
'                   "FALSE" into a Boolean, which CStr reads back in the system language
'----------------------------------------------------------
'----------------------------------------------------------
Public Sub SaveUserSetting(ByVal eSetting As peOBJ_MXTPES_LIBSTNGS, ByVal sValue As String)

    On Error GoTo ErrH:

Dim oDefault As mxMapsLibrary

    Set oDefault = Me.DefaultUserLibrary()
    With oDefault.Workbook.Worksheets(csLIBTECH_SHEET).Cells(eSetting, 1)
        .NumberFormat = "@"
        .Value = sValue
    End With
    oDefault.SaveLibrary

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsLibraries.SaveUserSetting", Err.Description, Erl

End Sub


'--------------------------
' Library Identification
'--------------------------

'----------------------------------------------------------
'-- Purpose       : The library carrying a given UID
'-- Prerequisites : none
'-- Invoked       : Me>SheetByKey ; mxMapsLocalizer>GetMapAvailableLanguages
'-- Args          : sUID - the library identifier
'-- Returns       : the mxMapsLibrary, Nothing when that UID is nowhere
'-- N.B           : the UID lets a map whose source lives in a user library load without opening the
'                   product one. Two copies of a library share their UID : the first found wins, and a
'                   caller that knows the folder uses Item instead
'----------------------------------------------------------
Public Function LibraryByUID(ByVal sUID As String) As mxMapsLibrary

    On Error GoTo ErrH:

    If Len(sUID) = 0 Then Exit Function
    Set LibraryByUID = Me.Item(sUID)

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsLibraries.LibraryByUID", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : The first library of a given role
'-- Prerequisites : none
'-- Invoked       : Me>OpenLibraries, >WriteTargetLibrary ; mmodCustomRibbon>PickLibraryFolder
'-- Args          : eRole            - PRODUCT, USER or REFERENCE
'                   bCreateIfMissing - mint the default file when no library has that role (USER only)
'-- Returns       : the mxMapsLibrary, Nothing when none and not to be created
'-- N.B           : answers the first library of that role : a precise library goes through LibraryByUID,
'                   since there may be several user libraries, and a write through WriteTargetLibrary
'----------------------------------------------------------
Public Function LibraryByRole( _
    ByVal eRole As peOBJ_MXTPES_LIBROLES, _
    Optional ByVal bCreateIfMissing As Boolean = True) As mxMapsLibrary

    On Error GoTo ErrH:

Dim oLibrary As mxMapsLibrary

    If ciLibraries.Count = 0 Then Discover

    For Each oLibrary In ciLibraries
        If oLibrary.Role = eRole Then
            Set LibraryByRole = oLibrary
            Exit Function
        End If
    Next oLibrary

    If Not bCreateIfMissing Then Exit Function

'---- the automatic bootstrap is for the user library only. The product and reference libraries
'     ship with the add-in : when one cannot be seen (renamed out of the pattern, moved, missing),
'     minting an empty one silently would capture every later import - or hide the reference
'     data - while the real one sits full somewhere else.
'     Callers get Nothing, per the tolerant contract bCreateIfMissing:=False already has
    If eRole <> peOBJ_MXTPES_LIBROLE_USER Then Exit Function

    Set LibraryByRole = CreateLibrary(BootstrapUserFolder(), csFILENAME_USER, eRole)

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsLibraries.LibraryByRole", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : The bootstrap user library, created when it does not exist yet
'-- Prerequisites : none
'-- Invoked       : Me>AddRegisteredFolder, >SaveUserSetting
'-- Args          : none
'-- Returns       : the mxMapsLibrary holding the folder registry
'-- N.B           : found by convention, not by the registry : it is the registry
'----------------------------------------------------------
Public Function DefaultUserLibrary() As mxMapsLibrary

    On Error GoTo ErrH:

Dim oLibrary As mxMapsLibrary

    Set oLibrary = New mxMapsLibrary
    If oLibrary.InitFromFile(BootstrapUserFolder(), csFILENAME_USER) Then
        Set DefaultUserLibrary = oLibrary
        Exit Function
    End If

    Set DefaultUserLibrary = CreateLibrary(BootstrapUserFolder(), csFILENAME_USER, peOBJ_MXTPES_LIBROLE_USER)

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsLibraries.DefaultUserLibrary", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Mints an empty, marked library file, in a folder made when missing
'-- Prerequisites : none
'-- Invoked       : Me>DefaultUserLibrary, >LibraryByRole
'-- Args          : sFolder / sFileName - where to create it ; eRole - its role
'-- Returns       : the new mxMapsLibrary
'-- N.B           : xlsx by design - a library holds worksheets only, no code.
'                   Stamped before the save, or the marker would not reach the file
'----------------------------------------------------------
Private Function CreateLibrary( _
    ByVal sFolder As String, ByVal sFileName As String, _
    ByVal eRole As peOBJ_MXTPES_LIBROLES) As mxMapsLibrary

    On Error GoTo ErrH:

Dim oWorkbook   As Workbook
Dim oSheet      As Worksheet
Dim bAlerts     As Boolean

    Dim mxShtSwitchHold As mxMapsSheetSwitchByCodeHold
    Set mxShtSwitchHold = ThisWorkbook.Maps.BeginSheetSwitchByCodeHold

'---- Never overwrite an existing file : SaveAs under DisplayAlerts = False would wipe a
'     library full of sources without a word
    If Len(Dir$(sFolder & sFileName)) > 0 Then _
        Err.Raise peERR_ERRHDL_CODENBR_LIBFILEEXISTS, "mxMapsLibraries.CreateLibrary", _
            "A file already sits at " & sFolder & sFileName & " : it carries no library marker."

    fmodFilesFunctions.EnsureFolder sFolder

    bAlerts = Application.DisplayAlerts
    Application.DisplayAlerts = False

    Set oWorkbook = Application.Workbooks.Add(xlWBATWorksheet)
    Set oSheet = oWorkbook.Worksheets.Add(AFTER:=oWorkbook.Worksheets(oWorkbook.Worksheets.Count))
    oSheet.Name = csLIBTECH_SHEET
    oWorkbook.SaveAs sFolder & sFileName, xlOpenXMLWorkbook
    oWorkbook.Close SaveChanges:=False

    Application.DisplayAlerts = bAlerts

'---- the file exists : the instance can stamp it through its own Workbook accessor
    Set CreateLibrary = New mxMapsLibrary
    CreateLibrary.InitFromFile sFolder, sFileName
    CreateLibrary.Stamp eRole
    CreateLibrary.SaveLibrary

    Me.Refresh

    Exit Function

ErrH:
    Application.DisplayAlerts = bAlerts
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsLibraries.CreateLibrary", Err.Description, Erl

End Function


'--------------------------
' Lifecycle
'--------------------------

'----------------------------------------------------------
'-- Purpose       : The open library workbooks, in resolution order (user, then product)
'-- Prerequisites : none
'-- Invoked       : -
'-- Args          : bOpenIfNeeded - open them on the fly (default True)
'-- Returns       : a Collection of Workbook, possibly empty
'-- N.B           : bOpenIfNeeded:=False is what lets a ribbon refresh answer without opening
'                   a single file. Discovery itself opens nothing - it reads markers through ExecuteExcel4Macro
'----------------------------------------------------------
Public Function OpenLibraries(Optional ByVal bOpenIfNeeded As Boolean = True) As Collection

    On Error GoTo ErrH:

Dim oLibrary    As mxMapsLibrary
Dim oWorkbook   As Workbook

    Set OpenLibraries = New Collection
    If ciLibraries.Count = 0 Then Discover

    For Each oLibrary In ciLibraries
        If bOpenIfNeeded Or oLibrary.IsOpen Then
            Set oWorkbook = oLibrary.Workbook
            If Not oWorkbook Is Nothing Then OpenLibraries.Add oWorkbook
        End If
    Next oLibrary

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsLibraries.OpenLibraries", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Persists every open library
'-- Prerequisites : none
'-- Invoked       : mxMapsTranslationAuthoring>DiscardTranslationMatrix
'-- Args          : none
'-- N.B           : for operations that may touch more than one library in one go - discarding
'                   a matrix clears a reference on its source, which can sit anywhere. Cheaper
'                   to save them all than to track which one moved
'----------------------------------------------------------
Public Sub SaveAllLibraries()

    On Error GoTo ErrH:

Dim oLibrary As mxMapsLibrary

    If ciLibraries.Count = 0 Then Discover

    '-- a shipped library opened read-only by design has nothing to save ; any other read-only one
    '   still raises in SaveLibrary - a lost write must never be silent
    For Each oLibrary In ciLibraries
        If oLibrary.IsOpen And Not oLibrary.OpensReadOnly Then oLibrary.SaveLibrary
    Next oLibrary
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsLibraries.SaveAllLibraries", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Closes every open library (add-in unload)
'-- Prerequisites : none
'-- Invoked       : mxMaps>ShutDown
'-- Args          : none
'-- N.B           : each library saves only what really changed. Closing is safe mid-session :
'                   every resolver reopens on demand
'----------------------------------------------------------
Public Sub CloseLibraries()

    On Error GoTo ErrH:

Dim oLibrary As mxMapsLibrary
Dim bEnableEvents   As Boolean

    bEnableEvents = Application.EnableEvents
    If ciLibraries.Count = 0 Then Exit Sub      'nothing discovered means nothing opened

    Application.EnableEvents = False

    For Each oLibrary In ciLibraries
        oLibrary.CloseLibrary
    Next oLibrary

    Application.EnableEvents = bEnableEvents

    Exit Sub

ErrH:
    Dim lErrN As Long, sErrSrc As String, sErrDesc As String, lErrLine As Long
    lErrN = Err.Number: sErrSrc = Err.Source: sErrDesc = Err.Description: lErrLine = Erl
    On Error Resume Next
    Application.EnableEvents = bEnableEvents
    On Error GoTo 0
    fmodErrors_RaiseError lErrN, sErrSrc, "mxMapsLibraries.CloseLibraries", sErrDesc, lErrLine

End Sub

'----------------------------------------------------------
'-- Purpose       : Shows one USER library and brings it to the front, for hand editing
'-- Prerequisites : none
'-- Invoked       : mmodCustomRibbon>RCbOpenLibrary
'-- Args          : sFullPath - the library, by full path ; "" = the default user library, minted
'                   when absent
'-- N.B           : an explicit path, never "the first user library" : several may coexist. A path that no
'                   user library carries (the file moved since the menu was built) raises
'-- N.B           : while a library is the active sheet, the groups whose commands work on ActiveWorkbook
'                   hide, and grLibrary leads back (mmodCustomRibbon>IsLibrarySheetActive)
'----------------------------------------------------------
Public Sub ShowLibraryForEditing(Optional ByVal sFullPath As String = "")

    On Error GoTo ErrH:

Dim oLibrary    As mxMapsLibrary
Dim oCandidate  As mxMapsLibrary

    Dim mxShtSwitchHold As mxMapsSheetSwitchByCodeHold
    Set mxShtSwitchHold = ThisWorkbook.Maps.BeginSheetSwitchByCodeHold

    If Len(sFullPath) = 0 Then
        Set oLibrary = Me.DefaultUserLibrary()
    Else
        If ciLibraries.Count = 0 Then Discover
        For Each oCandidate In Me.LibrariesOfRole(peOBJ_MXTPES_LIBROLE_USER)
            If StrComp(oCandidate.FullPath, sFullPath, vbTextCompare) = 0 Then
                Set oLibrary = oCandidate
                Exit For
            End If
        Next oCandidate
        If oLibrary Is Nothing Then _
            Err.Raise peERR_ERRHDL_CODENBR_LIBFILENOTFOUND, "mxMapsLibraries.ShowLibraryForEditing", _
                "No user library at " & sFullPath
    End If

    oLibrary.Visible = True
    If oLibrary.IsOpen Then oLibrary.Workbook.Activate

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsLibraries.ShowLibraryForEditing", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Puts a library shown for hand editing back out of sight, offering first to save
'                   what was changed in it
'-- Prerequisites : none
'-- Invoked       : mmodCustomRibbon>RCbHideLibrary
'-- Args          : oLibrary - the library to hide
'-- N.B           : the twin of ShowLibraryForEditing. Asked only when a save can succeed : a read-only
'                   library (shipped, User build) cannot keep anything typed into it, which
'                   WarnShippedLibraryShown says when it is shown
'-- N.B           : "No" hides the library without saving it yet, and discards nothing : it stays open,
'                   hidden, and mxMapsLibrary>CloseLibrary saves whatever changed when the add-in shuts
'                   down
'-- N.B           : no hold taken here : mxMapsLibrary>Visible takes its own, around the window change
'                   only - the workbook activated next is the program's doing, the guard lets it through
'----------------------------------------------------------
Public Sub HideLibraryAfterEditing(ByVal oLibrary As mxMapsLibrary)

    On Error GoTo ErrH:

    If Not oLibrary.IsOpen Then Exit Sub        'closed : already out of sight

    If oLibrary.IsWritable Then
        If Not oLibrary.Workbook.Saved Then
            With ThisWorkbook.Maps.MapsLocalizer
                Select Case MsgBox(.GetTextWith("MBX_USRWARNG_MSG_TEXT_SAVELIBRARYBEFOREHIDING", oLibrary.FileName), _
                                   vbYesNoCancel + vbQuestion, .GetText("MBX_USRWARNG_MSG_TITL_SAVELIBRARYBEFOREHIDING"))
                    Case vbYes:     oLibrary.SaveLibrary
                    Case vbNo       'hidden as is : saved at shutdown (mxMapsLibrary>CloseLibrary)
                    Case vbCancel:  Exit Sub
                End Select
            End With
        End If
    End If

    oLibrary.Visible = False

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsLibraries.HideLibraryAfterEditing", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Warns, once per display, that a shipped library the user has just shown is
'                   read-only : nothing typed into it can be saved, and it will close without saving
'-- Prerequisites : none
'-- Invoked       : mxAppEventsManager>coAppEvent_WorkbookActivate
'-- Args          : wb - the workbook being activated
'-- N.B           : the libraries are opened hidden with events off (mxMapsLibrary>Workbook), so the
'                   activation of a visible shipped library is the user unhiding it (View > Unhide).
'                   Once per display : the mark is cleared when it closes (GuardShippedLibraryOnClose).
'                   User build only - OpensReadOnly is False in the dev build
'----------------------------------------------------------
Public Sub WarnShippedLibraryShown(ByVal wb As Workbook)

    On Error GoTo ErrH:

Dim oLibrary    As mxMapsLibrary
Dim sKey        As String

    Set oLibrary = ShippedLibraryOf(wb)
    If oLibrary Is Nothing Then Exit Sub
    If Not wb.Windows(1).Visible Then Exit Sub

    sKey = LCase$(oLibrary.FullPath)
    If cdctShownWarned Is Nothing Then Set cdctShownWarned = New gpcDictionary
    If cdctShownWarned.Exists(sKey) Then Exit Sub
    cdctShownWarned.Add sKey, True

    With ThisWorkbook.Maps.MapsLocalizer
        MsgBox oLibrary.FileName & vbNewLine & vbNewLine & .GetText("MBX_USRWARNG_MSG_TEXT_SHIPPEDLIBRARYSHOWN"), _
               vbInformation, .GetText("MBX_USRWARNG_MSG_TITL_SHIPPEDLIBRARYSHOWN")
    End With

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsLibraries.WarnShippedLibraryShown", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Closes a shipped library without saving
'-- Prerequisites : none
'-- Invoked       : mxAppEventsManager>coAppEvent_WorkbookBeforeClose
'-- Args          : wb - the workbook about to close
'-- Returns       : True when wb is a shipped library - the caller has nothing else to do with it
'-- N.B           : it is open read-only by design : Excel would ask to save, then offer Save As, and
'                   a copy saved next to the add-in carries the prefix and the marker - a second
'                   library of the same role, which makes the discovery raise. Marked saved instead :
'                   whatever was typed is dropped, and the file is reopened, hidden and as shipped,
'                   on the next need (mxMapsLibrary>Workbook resolves it fresh at every call)
'----------------------------------------------------------
Public Function GuardShippedLibraryOnClose(ByVal wb As Workbook) As Boolean

    On Error GoTo ErrH:

Dim oLibrary    As mxMapsLibrary
Dim sKey        As String

    Set oLibrary = ShippedLibraryOf(wb)
    If oLibrary Is Nothing Then Exit Function

    wb.Saved = True

    sKey = LCase$(oLibrary.FullPath)
    If Not cdctShownWarned Is Nothing Then
        If cdctShownWarned.Exists(sKey) Then cdctShownWarned.Remove sKey
    End If

    GuardShippedLibraryOnClose = True

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsLibraries.GuardShippedLibraryOnClose", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : The library a workbook is, when it is a shipped one opened read-only by design
'-- Prerequisites : none
'-- Invoked       : Me>WarnShippedLibraryShown, >GuardShippedLibraryOnClose
'-- Args          : wb - any workbook
'-- Returns       : the library ; Nothing for any other workbook, and always in the dev build
'-- N.B           : resolved through LibraryOfSheet on the first worksheet - every library has one,
'                   its marker sheet at least
'----------------------------------------------------------
Private Function ShippedLibraryOf(ByVal wb As Workbook) As mxMapsLibrary

    On Error GoTo ErrH:

Dim oLibrary As mxMapsLibrary

    Set oLibrary = Me.LibraryOfSheet(wb.Worksheets(1))
    If oLibrary Is Nothing Then Exit Function
    If oLibrary.OpensReadOnly Then Set ShippedLibraryOf = oLibrary

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsLibraries.ShippedLibraryOf", Err.Description, Erl

End Function


'--------------------------
' Resolution
'--------------------------

'----------------------------------------------------------
'-- Purpose       : The list key of a source sheet : UID, folder, file and codename
'-- Prerequisites : oSheet lives in a workbook on disk
'-- Invoked       : Me>MakeMapSourceGroupKey ; mxMapsGroupsListSheet>StartGroupsListModification ;
'                   mxMapsSourcesSearch>BuildSourcesIndex ;
'                   mxMapsTranslationAuthoring>GetEditableTranslationMatrices ; ufMapChoice>UserForm_Activate
'                   ; ufMapsInfos>UserForm_QueryClose
'-- Args          : oSheet - the source sheet the key must designate
'-- Returns       : the four legs, joined by the project field splitter
'-- N.B           : derived from the sheet, so that the four legs always agree. The file is one of them :
'                   two copies of one library carry the same UID, may hold the same codename, and be
'                   edited apart. This key lives only for the duration of the wizard ; a map stores the
'                   UID, which survives a rename
'----------------------------------------------------------
Public Function MakeMapSourceKey(ByRef oSheet As Worksheet) As String

    On Error GoTo ErrH:

Dim sSep As String

    If oSheet Is Nothing Then Exit Function
    sSep = ThisWorkbook.PROJECTFIELDSPLITTER
    MakeMapSourceKey = Me.LibraryUIDOfSheet(oSheet) & sSep & _
                       oSheet.Parent.Path & Application.PathSeparator & sSep & _
                       oSheet.Parent.Name & sSep & oSheet.CodeName

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsLibraries.MakeMapSourceKey", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : The composite key of a sources group : a map source restricted to one group of one
'                   groups list
'-- Prerequisites : none
'-- Invoked       : mxMapsTaxonomyCoverage>BuildSourcesGroups
'-- Args          : oSheet - the source sheet ; sGrpsListCodeName - the list ; sGroupID - raw GroupID
'-- Returns       : the 6-leg key, "" when the source key itself cannot be minted
'-- N.B           : the source key with two legs appended, never a second format : one minter, one
'                   parser, and a plain source key stays a valid prefix of a sources group key
'-- N.B           : the raw GroupID, external space - the padded one belongs to the drawing side
'----------------------------------------------------------
Public Function MakeMapSourceGroupKey( _
    ByRef oSheet As Worksheet, _
    ByVal sGrpsListCodeName As String, _
    ByVal sGroupID As String) As String

    On Error GoTo ErrH:

Dim sBase As String

    sBase = Me.MakeMapSourceKey(oSheet)
    If Len(sBase) = 0 Then Exit Function
    MakeMapSourceGroupKey = sBase & ThisWorkbook.PROJECTFIELDSPLITTER & sGrpsListCodeName & _
                            ThisWorkbook.PROJECTFIELDSPLITTER & sGroupID

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsLibraries.MakeMapSourceGroupKey", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Splits a list key back into its four legs
'-- Prerequisites : sKey came from MakeMapSourceKey
'-- Invoked       : mxMapsGroupsListSheet>ControlGroupsList, >CreateGroupsMatrixSheet, >SaveGroupsListCopy,
'                   >SectorsOfCodeSpaceLevel1, >SourceOfMatrix ; mxMapSourceSheet>FinalizeMapSource ;
'                   mxMapsTaxonomyCoverage>BuildSourcesGroups ; ufAddNewGroupsMatrix>SelectedSource ;
'                   ufMapChoice>CmbBox_MapChce_Change ; ufMapeXlsmObjects>UserForm_QueryClose ;
'                   ufMapsInfos>coMapsTrvw_NodeSelected
'-- Args          : sKey - the key ; the four out parameters
'-- the two trailing legs are the sources group legs (groups list codename, raw GroupID) : a plain source
'   key simply leaves them empty, so one parser serves both shapes and no caller changes
'----------------------------------------------------------
Public Sub GetMapSourceKeyComponents( _
    ByVal sKey As String, _
    ByRef sLibraryUID As String, ByRef sFolder As String, _
    ByRef sFileName As String, ByRef sCodeName As String, _
    Optional ByRef sGrpsListCodeName As String, _
    Optional ByRef sGroupID As String)
                                     
Dim asLegs() As String

    sLibraryUID = vbNullString: sFolder = vbNullString
    sFileName = vbNullString: sCodeName = vbNullString
    sGrpsListCodeName = vbNullString: sGroupID = vbNullString
    If Len(sKey) = 0 Then Exit Sub

    asLegs = Split(sKey, ThisWorkbook.PROJECTFIELDSPLITTER)
    If UBound(asLegs) < 3 Then Exit Sub

    sLibraryUID = asLegs(0)
    sFolder = asLegs(1)
    sFileName = asLegs(2)
    sCodeName = asLegs(3)
    If UBound(asLegs) >= 5 Then
        sGrpsListCodeName = asLegs(4)
        sGroupID = asLegs(5)
    End If

End Sub

'----------------------------------------------------------
'-- Purpose       : The sheet identified by (library UID, codename)
'-- Prerequisites : none
'-- Invoked       : Me>SheetByFullKey ; mxMapsGroupsListSheet>ControlGroupsList ; mxMapSourceSheet>SourceSheet
'                   ; mxMapsTranslationAuthoring>DeriveTranslationMatrix, >MatrixLanguages
'-- Args          : sLibraryUID / sCodeName - the composite identity
'-- Returns       : the worksheet, Nothing when that pair is nowhere
'-- N.B           : opens only the library carrying that UID
'----------------------------------------------------------
Public Function SheetByKey(ByVal sLibraryUID As String, ByVal sCodeName As String) As Worksheet

    On Error GoTo ErrH:

Dim oLibrary As mxMapsLibrary

    If Len(sLibraryUID) = 0 Or Len(sCodeName) = 0 Then Exit Function

    Set oLibrary = Me.LibraryByUID(sLibraryUID)
    If oLibrary Is Nothing Then Exit Function

    Set SheetByKey = oLibrary.SheetByCodeName(sCodeName)

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsLibraries.SheetByKey", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Resolves a source from its stored identity
'-- Prerequisites : none
'-- Invoked       : mxMapBackupSheet>LoadSettingsMapSourceSettings ; mxMapSourceSheet>FinalizeMapSource ;
'                   mxMapsGroupsListSheet (5 procedures) ; mxMapsTaxonomyCoverage>BuildSourcesGroups ;
'                   ufAddNewGroupsMatrix>SelectedSource ; ufMapChoice>CmbBox_MapChce_Change ;
'                   ufMapeXlsmObjects>UserForm_QueryClose ; ufMapsInfos>coMapsTrvw_NodeSelected
'-- Args          : sUID / sFolder / sFileName / sCodeName - the stored identity
'-- Returns       : the worksheet, Nothing when nowhere
'-- N.B           : two disjoint regimes, not a cascade of fallbacks. No UID : the codename alone. UID
'                   known : the stored file first, because only the file tells two copies of a library
'                   apart, then the UID wherever the library sits
'-- N.B           : the codename alone is never tried when the UID is known : it would hand back the first
'                   homonym and silently rebind a PRODUCT map onto a USER source
'----------------------------------------------------------
Public Function SheetByFullKey( _
    ByVal sUID As String, ByVal sFolder As String, ByVal sFileName As String, _
    ByVal sCodeName As String) As Worksheet

    On Error GoTo ErrH:

Dim oCandidate As mxMapsLibrary

    If Len(sCodeName) = 0 Then Exit Function

'---- no UID : the pre-composite-key contract
    If Len(sUID) = 0 Then
        Set SheetByFullKey = Me.SheetByCodeName(sCodeName)
        Exit Function
    End If

'---- UID known : the exact file first, when it is still where it was left
    If Len(sFolder) > 0 And Len(sFileName) > 0 Then
        Set oCandidate = New mxMapsLibrary
        If oCandidate.InitFromFile(sFolder, sFileName) Then
            If StrComp(oCandidate.UID, sUID, vbTextCompare) = 0 Then _
                Set SheetByFullKey = oCandidate.SheetByCodeName(sCodeName)
        End If
    End If

'---- gone from there : the library moved or was renamed, its UID finds it anyway
    If SheetByFullKey Is Nothing Then Set SheetByFullKey = Me.SheetByKey(sUID, sCodeName)

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsLibraries.SheetByFullKey", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Finds any sheet by codename across the libraries
'-- Prerequisites : none
'-- Invoked       : Me (4 procedures) ; mxMap>GrpLstSheetName, >SourceSheetName ;
'                   mxMapsGroupsListSheet>GroupsListCodeSpaces, >GroupsListTranslationSheetCodeName,
'                   >GroupsListTranslationWorkbook ; mxMapSourceSheet>SourceSheet ;
'                   mxMapsTranslationAuthoring>CreateTranslationMatrix
'-- Args          : sCodeName - the sheet codename
'-- Returns       : the worksheet, Nothing when nowhere
'-- N.B           : type-agnostic on purpose - sources, translation matrices and groups lists
'                   all live in the libraries and are all keyed by codename. Tolerant :
'                   Nothing when unknown (RequiredSheetByCodeName is the loud one).
'                   First match wins, user libraries first : prefer SheetByKey whenever the
'                   library is known, this one cannot tell two homonyms apart
'----------------------------------------------------------
Public Function SheetByCodeName(ByVal sCodeName As String) As Worksheet

    On Error GoTo ErrH:

Dim oLibrary As mxMapsLibrary

    If Len(sCodeName) = 0 Then Exit Function
    If ciLibraries.Count = 0 Then Discover

    For Each oLibrary In ciLibraries
        Set SheetByCodeName = oLibrary.SheetByCodeName(sCodeName)
        If Not SheetByCodeName Is Nothing Then Exit Function
    Next oLibrary

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsLibraries.SheetByCodeName", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Same as SheetByCodeName, but raises when the sheet is nowhere
'-- Prerequisites : none
'-- Invoked       : mxMapsCodeSpacesSheet>CodeSpacesSheet, >SectorsTypesSheet ; mxMapsGroupsListSheet (8 procedures) ;
'                   mxMapsTaxonomySheet>TaxonomySheet ; xdevProjectObjectsTests>xdevProbeDetectCodeSpaces, >xdevProbeGroupWidth
'-- Args          : sCodeName - the sheet codename
'-- Returns       : the worksheet, never Nothing
'-- N.B           : the project resolver contract - never degrade a required call into a
'                   tolerant one. A missing matrix here means a broken reference, not an option
'----------------------------------------------------------
Public Function RequiredSheetByCodeName( _
    ByVal sCodeName As String, _
    Optional ByVal eRequiredRole As peOBJ_MXTPES_LIBROLES = 0) As Worksheet

    On Error GoTo ErrH:

Dim oLibrary As mxMapsLibrary

    Set RequiredSheetByCodeName = Me.SheetByCodeName(sCodeName)
    If RequiredSheetByCodeName Is Nothing Then _
        Err.Raise peERR_ERRHDL_CODENBR_SHEETNOTFOUND, "mxMapsLibraries.RequiredSheetByCodeName", _
            "No library nor the add-in holds the sheet " & sCodeName

'---- ... and it came from the right library, when the caller says which : SheetByCodeName takes the first
'     match, user libraries first, so a user library carrying a sheet of the reference data would silently
'     shadow the whole referential
    If eRequiredRole <> 0 Then
        Set oLibrary = Me.LibraryOfSheet(RequiredSheetByCodeName)
        If oLibrary Is Nothing Then _
            Err.Raise peERR_ERRHDL_CODENBR_SHEETWRONGLIBRARY, "mxMapsLibraries.RequiredSheetByCodeName", _
                "The sheet " & sCodeName & " was served by a workbook that is not a library."
        If oLibrary.Role <> eRequiredRole Then _
            Err.Raise peERR_ERRHDL_CODENBR_SHEETWRONGLIBRARY, "mxMapsLibraries.RequiredSheetByCodeName", _
                "The sheet " & sCodeName & " was served by " & oLibrary.FileName & _
                ", whose role is not the one the caller requires."
    End If

    Exit Function
    
ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsLibraries.RequiredSheetByCodeName", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Finds a sheet by name across the libraries, in resolution order
'-- Prerequisites : none
'-- Invoked       : mxMapSourceSheet>ShowMapSourceExample, >SourceSheet ;
'                   xdevImportSVG>BuildTranslationMatrixForImportedSource
'-- Args          : sSheetName - the tab name
'-- Returns       : the worksheet, Nothing when no library holds it
'-- N.B           : prefer SheetByKey : a tab name is renamed by the user at will, and two
'                   libraries may well hold the same one. This exists for the paths not yet
'                   converted to the codename identity
'----------------------------------------------------------
Public Function SheetByName(ByVal sSheetName As String) As Worksheet

    On Error GoTo ErrH:

Dim oLibrary As mxMapsLibrary

    If Len(sSheetName) = 0 Then Exit Function
    If ciLibraries.Count = 0 Then Discover

'---- no IsOpen guard, on purpose : the twin resolver SheetByCodeName opens what it needs, and
'     a library that is merely closed must not read as absent. Safe here - the three callers
'     (mxMapSourceSheet twice, xdevImportSVG) all resolve a source on demand, none of them
'     sits on the start-up or probing path that made Ctrl+N loop
    For Each oLibrary In ciLibraries
        Set SheetByName = oLibrary.SheetByName(sSheetName)
        If Not SheetByName Is Nothing Then Exit Function
    Next oLibrary

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsLibraries.SheetByName", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Every sheet of a type, across the libraries
'-- Prerequisites : none
'-- Invoked       : mxMapsCodeListsSheet>LoadCodeLists ; mxMapsGroupsListSheet>GetAvailableGroupsLists ;
'                   mxMapsSourcesSearch>BuildSourcesIndex ;
'                   mxMapsTranslationAuthoring>GetEditableTranslationMatrices,
'                   >GetOwnersWithoutTranslationMatrix
'-- Args          : eSheetType    - the type to collect
'                   bOpenIfNeeded - open the libraries on the fly (default True). False lets
'                                   a ribbon refresh answer from what is already open, which
'                                   is what keeps Ctrl+N from opening every library
'-- Returns       : a Collection of Worksheet, in resolution order (user, product, add-in)
'-- N.B           : not deduplicated : two libraries may hold the same codename, and they are two
'                   different sheets. Callers read each sheet through the object they are handed, never
'                   through its codename, which would list one source twice
'----------------------------------------------------------
Public Function SheetsOfTypeAcrossLibraries( _
    ByVal eSheetType As peOBJ_MTYPES_SHTTYPES, _
    Optional ByVal bOpenIfNeeded As Boolean = True) As Collection
    
    On Error GoTo ErrH:

Dim oLibrary    As mxMapsLibrary
Dim oSheet      As Worksheet

    Set SheetsOfTypeAcrossLibraries = New Collection
    If ciLibraries.Count = 0 Then Discover

    For Each oLibrary In ciLibraries
        If bOpenIfNeeded Or oLibrary.IsOpen Then
            For Each oSheet In oLibrary.SheetsOfType(eSheetType)
                SheetsOfTypeAcrossLibraries.Add oSheet
            Next oSheet
        End If
    Next

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsLibraries.SheetsOfTypeAcrossLibraries", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Visible name of a source, from its codename, wherever it lives
'-- Prerequisites : none
'-- Invoked       : xdevSmokeTest>DrawMapHeadless
'-- Args          : sCodeName - the source sheet codename
'-- Returns       : the tab name, "" when the source is unreachable (library absent, source
'                   deleted) - callers must treat empty as "no source"
'-- N.B           : codename only, so it answers for the first homonym. A caller holding the
'                   library reads oLibrary.SheetByCodeName(...).Name instead
'----------------------------------------------------------
Public Function SourceSheetNameOf(ByVal sCodeName As String) As String

    On Error GoTo ErrH:

Dim oSheet As Worksheet

    Set oSheet = Me.SheetByCodeName(sCodeName)
    If Not oSheet Is Nothing Then SourceSheetNameOf = oSheet.Name

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsLibraries.SourceSheetNameOf", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : The library a given sheet lives in
'-- Prerequisites : none
'-- Invoked       : Me>CopySheetToActiveWorkbook, >LibraryOf, >LibraryUIDOfSheet ;
'                   mmodCustomRibbon>ActiveSheetLibrary ; mxMapsGroupsListSheet>SaveGroupsListCopy,
'                   >StartGroupsListModification ; mxMapSourceSheet>FinalizeMapSource ;
'                   mxMapsSheets>IsAGroupsListWorkingCopy, >IsAProcessedMapSourceSheet ;
'                   mxMapsTranslationAuthoring>CreateTranslationMatrix, >ImportTranslationMatrixToAddIn
'-- Args          : oSheet - any sheet
'-- Returns       : the mxMapsLibrary, Nothing when the sheet is not in a library
'-- N.B           : matched on the parent workbook, not on a role : with several user
'                   libraries, comparing against "the" user library would miss all but the first
'----------------------------------------------------------
Public Function LibraryOfSheet(ByRef oSheet As Worksheet) As mxMapsLibrary

    On Error GoTo ErrH:

Dim oLibrary As mxMapsLibrary

    If oSheet Is Nothing Then Exit Function
    If ciLibraries.Count = 0 Then Discover

    For Each oLibrary In ciLibraries
        If oLibrary.IsOpen Then
            If oSheet.Parent Is oLibrary.Workbook Then
                Set LibraryOfSheet = oLibrary
                Exit Function
            End If
        End If
    Next oLibrary

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsLibraries.LibraryOfSheet", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : The library that receives a write of a given role : an imported or created
'                   source, a groups list, a minted serial
'-- Prerequisites : none
'-- Invoked       : Me>MoveSheetToLibrary, >CopySheetToActiveWorkbook ;
'                   mxMapSourceSheet>FinalizeMapSource ;
'                   mxMapsGroupsListSheet>SaveGroupsListCopy, >GenerateGroupsListFromMatrix
'-- Args          : eRole            - USER or PRODUCT ; 0 (default) = the current TargetRole
'                   bCreateIfMissing - mint the library when it does not exist (USER : MySources)
'-- Returns       : the mxMapsLibrary ; Nothing when absent and not to be created
'-- N.B           : USER always means MapeXlsm_MySources.xlsx in the add-in folder - the file the
'                   user settings live in. Never "the first user library found", which folder and
'                   Dir$ order decide : a MapeXlsm_Atlas.xlsx beside it would capture the writes
'                   while the settings stay in MySources. The other user libraries are read, and
'                   edited by hand ; the code never writes to them
'-- N.B           : the discovered instance is returned when MySources is in the list, the one
'                   every other resolver hands out ; DefaultUserLibrary only when it must be minted
'----------------------------------------------------------
Public Function WriteTargetLibrary( _
    Optional ByVal eRole As peOBJ_MXTPES_LIBROLES = 0, _
    Optional ByVal bCreateIfMissing As Boolean = True) As mxMapsLibrary

    On Error GoTo ErrH:

Dim oLibrary    As mxMapsLibrary
Dim sDefault    As String

    If eRole = 0 Then eRole = Me.TargetRole

    If eRole <> peOBJ_MXTPES_LIBROLE_USER Then
        Set WriteTargetLibrary = Me.LibraryByRole(eRole, bCreateIfMissing)
        Exit Function
    End If

    If ciLibraries.Count = 0 Then Discover
    sDefault = BootstrapUserFolder() & csFILENAME_USER
    For Each oLibrary In Me.LibrariesOfRole(peOBJ_MXTPES_LIBROLE_USER)
        If StrComp(oLibrary.FullPath, sDefault, vbTextCompare) = 0 Then
            Set WriteTargetLibrary = oLibrary
            Exit Function
        End If
    Next oLibrary

    If bCreateIfMissing Then Set WriteTargetLibrary = Me.DefaultUserLibrary()

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsLibraries.WriteTargetLibrary", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : The UID of the library a sheet belongs to
'-- Prerequisites : none
'-- Invoked       : Me>MakeMapSourceKey ; mxMapsGroupsListSheet>ControlGroupsList ;
'                   mxMapSourceSheet>SetSourceSheetIdentity ;
'                   mxMapsTranslationAuthoring>DeriveTranslationMatrix
'-- Args          : oSheet - a sheet living in a library
'-- Returns       : the UID, "" when the sheet is not in a library (the add-in itself)
'----------------------------------------------------------
Public Function LibraryUIDOfSheet(ByRef oSheet As Worksheet) As String

    On Error GoTo ErrH:

Dim oLibrary As mxMapsLibrary

    Set oLibrary = Me.LibraryOfSheet(oSheet)
    If Not oLibrary Is Nothing Then LibraryUIDOfSheet = oLibrary.UID

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsLibraries.LibraryUIDOfSheet", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : The role of the library a sheet lives in
'-- Prerequisites : none
'-- Invoked       : mxMapSourceSheet>FinalizeMapSource ; mxMapsTranslationAuthoring>DeriveTranslationMatrix,
'                   >IsUserEditable
'-- Args          : oSheet - any sheet
'-- Returns       : the role, or 0 when the sheet is not in a library (add-in itself)
'-- N.B           : this is how a companion finds its destination : it follows its owner. A
'                   translation matrix of a PRODUCT source belongs in PRODUCT, whoever runs
'                   the import
'----------------------------------------------------------
Public Function LibraryOf(ByRef oSheet As Worksheet) As peOBJ_MXTPES_LIBROLES

    On Error GoTo ErrH:

Dim oLibrary As mxMapsLibrary

    Set oLibrary = Me.LibraryOfSheet(oSheet)
    If Not oLibrary Is Nothing Then LibraryOf = oLibrary.Role

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsLibraries.LibraryOf", Err.Description, Erl

End Function



'--------------------------
' Moving sheets in and out
'--------------------------

'----------------------------------------------------------
'-- Purpose       : Moves an authored source sheet from the visible workbook into a library
'-- Prerequisites : sVisibleName exists in ActiveWorkbook
'-- Invoked       : mxMapsGroupsListSheet>GenerateGroupsListFromMatrix, >SaveGroupsListCopy ;
'                   mxMapSourceSheet>FinalizeMapSource
'-- Args          : sVisibleName - the sheet visible name in the user workbook
'                   eRole        - target role ; 0 (default) = the current TargetRole
'-- Returns       : the sheet codename in the library
'-- N.B           : lives here and not in mxMapsSheets : that service knows nothing of
'                   libraries, and making it depend on peOBJ_MXTPES_LIBROLES would close a
'                   compile-time cycle (it owns peOBJ_MTYPES_SHTTYPES, which this module needs).
'                   The sheet keeps its codename in a user library, unless one of its sheets has it ; in the
'                   product library it takes a reserved one. The caller reads the codename returned
'----------------------------------------------------------
Public Function MoveSheetToLibrary( _
    ByVal sVisibleName As String, _
    Optional ByVal eRole As peOBJ_MXTPES_LIBROLES = 0) As String

    On Error GoTo ErrH:

Dim oLibrary        As mxMapsLibrary
Dim oSourceSheet    As Worksheet
Dim oMovedSheet     As Worksheet
Dim sCodeName       As String

    Set oLibrary = Me.WriteTargetLibrary(eRole)
    If oLibrary Is Nothing Then Exit Function

'---- held and tested : Workbook is a tolerant resolver (Nothing when the file is not where
'     the session-cached object believes it is - typically files renamed on disk without a
'     Refresh). Loud raise if is nothing
    Dim oLibraryWbk As Workbook
    Set oLibraryWbk = oLibrary.Workbook
    If oLibraryWbk Is Nothing Then _
        Err.Raise peERR_ERRHDL_CODENBR_LIBFILENOTFOUND, "mxMapsLibraries.MoveSheetToLibrary", _
            "The library file cannot be reached : " & oLibrary.FullPath & _
            " - it may have been renamed or deleted on disk. Refresh the libraries and try again."

    With ThisWorkbook.Maps.MapsSheets
        Set oSourceSheet = .SetSheet(ActiveWorkbook, sVisibleName)
        sCodeName = oSourceSheet.CodeName
        If oLibrary.Role <> peOBJ_MXTPES_LIBROLE_USER Or Not oLibrary.SheetByCodeName(sCodeName) Is Nothing Then _
            sCodeName = Me.NewCodeName(.CodeNamePrefixOf(sCodeName), oLibraryWbk)
        Set oMovedSheet = .CopySheetTo(oSourceSheet, oLibraryWbk, , sCodeName)
        .DeleteSheet oSourceSheet
    End With

    oLibrary.SaveLibrary
    MoveSheetToLibrary = oMovedSheet.CodeName

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsLibraries.MoveSheetToLibrary", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Spawns a working copy of a sheet (add-in template, or library source)
'                   into the ActiveWorkbook, with a codename free against the registered sources
'-- Prerequisites : no modal form displayed when the sheet is a library's (mxMapsSheets>SetSheetCodeName)
'-- Invoked       : mxMaps>AddNewMapSourceSheet, >ProcessMapSources ;
'                   mxMapsGroupsListSheet>GenerateGroupsListFromMatrix, >StartGroupsListModification ;
'                   xdevImportSVG>BuildSourcesFromArgSheet
'-- Args          : oSourceSheet - the template or library sheet to spawn a copy from
'-- Returns       : the working copy created in the ActiveWorkbook
'-- N.B           : the codename is free in every library, so MoveSheetToLibrary can keep it
'----------------------------------------------------------
Public Function CopySheetToActiveWorkbook(ByVal oSourceSheet As Worksheet) As Worksheet

    On Error GoTo ErrH:

Dim oLibrary    As mxMapsLibrary
Dim oDestWbk    As Workbook
Dim bWasSaved   As Boolean

    Dim mxShtSwitchHold As mxMapsSheetSwitchByCodeHold
    Set mxShtSwitchHold = ThisWorkbook.Maps.BeginSheetSwitchByCodeHold

    Application.ScreenUpdating = False

'---- Capture the user workbook before any unhide : showing the add-in or a library makes it
'     the ActiveWorkbook, so ActiveWorkbook must not be read after this point
    Set oDestWbk = ActiveWorkbook

'---- The library the sheet comes from, Nothing for an add-in template
    Set oLibrary = Me.LibraryOfSheet(oSourceSheet)
    If Not oLibrary Is Nothing Then bWasSaved = oLibrary.Workbook.Saved

    With ThisWorkbook.Maps.MapsSheets
        Set CopySheetToActiveWorkbook = .CopySheetTo(oSourceSheet, oDestWbk, , _
            Me.NewCodeName(.CodeNamePrefixOf(oSourceSheet.CodeName), oDestWbk))
    End With

'---- Nothing changed in the library, but showing its window for the copy marked it dirty
    If bWasSaved Then oLibrary.Workbook.Saved = True

'---- Restore the clean visible name (a homonym in the workbook appended " (N)")
    On Error Resume Next
    CopySheetToActiveWorkbook.Name = oSourceSheet.Name
    On Error GoTo ErrH:

    oDestWbk.Activate
    Application.ScreenUpdating = True

    Exit Function

ErrH:
    Dim lErrN As Long, sErrSrc As String, sErrDesc As String, lErrLine As Long
    lErrN = Err.Number: sErrSrc = Err.Source: sErrDesc = Err.Description: lErrLine = Erl
    On Error Resume Next
    If bWasSaved Then oLibrary.Workbook.Saved = True
    Application.ScreenUpdating = True
    On Error GoTo 0
    fmodErrors_RaiseError lErrN, sErrSrc, "mxMapsLibraries.CopySheetToActiveWorkbook", sErrDesc, lErrLine

End Function

'----------------------------------------------------------
'-- Purpose       : A codename for a sheet about to enter a workbook : free in that workbook and in every
'                   library, reserved serial in the product library, user serial anywhere else
'-- Prerequisites : none
'-- Invoked       : Me>CopySheetToActiveWorkbook, >MoveSheetToLibrary ;
'                   mxMapsTranslationAuthoring>DeriveTranslationMatrix, >ImportTranslationMatrixToAddIn
'-- Args          : sPrefix - the type prefix (mxMapsSheets>CodeNamePrefixOf)
'                   oWbk    - the workbook the sheet goes to
'-- Returns       : the codename
'-- N.B           : free in every library, because a drawn map keeps its groups list by codename alone, the
'                   user libraries first : a user list must not take a product list's codename
'----------------------------------------------------------
Public Function NewCodeName(ByVal sPrefix As String, ByRef oWbk As Workbook) As String

    On Error GoTo ErrH:

    If Me.LibraryOf(oWbk.Worksheets(1)) = peOBJ_MXTPES_LIBROLE_PRODUCT Then
        NewCodeName = ThisWorkbook.Maps.MapsSheets.NewReservedCodeName(sPrefix, oWbk)
    Else
        Do
            NewCodeName = ThisWorkbook.Maps.MapsSheets.NewUserCodeName(sPrefix, oWbk)
        Loop Until Me.SheetByCodeName(NewCodeName) Is Nothing
    End If

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsLibraries.NewCodeName", Err.Description, Erl

End Function


'----------------------------------------------------------
' Events (Class)
'----------------------------------------------------------

Private Sub Class_Initialize()
    Set ciLibraries = New Collection
End Sub


