VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "mxMapsLibrary"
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
' Class name    :   mxMapsLibrary
' Hierarchy     :   ThisWorkbook > mxMaps > mxMapsLibraries > mxMapsLibrary
' Purpose       :   One map-source library : an .xlsx workbook holding map source sheets,
'                   their translation matrices and their groups lists, out of the .xlam.
'                   Knows its own identity, where it sits, and how to open itself.
'                   Finding and enumerating libraries is mxMapsLibraries' business.
' Depends on    :   mxMaps, mxMapsSheets, mxMapsLibraries (peOBJ_MXTPES_LIBROLES), gpcDictionary
'
' N.B:
' Identity      :   a library declares itself through a marker sheet, never through its path or its file
'                   name : a renamed or moved file is still the same library.
'                   The marker holds a generated UID, the role, a schema version and, for the shipped
'                   libraries, the release version (stamped at build). The role says who may write, the
'                   UID which file a sheet comes from : several user libraries can coexist.
'                   A duplicated library shares its UID : the full identity is UID + folder + file name.
' Reading       :   the marker of a library is read without opening the workbook, through
'                   ExecuteExcel4Macro, so that a ribbon refresh opens no file. Excel 4.0 macros can be
'                   disabled by policy, hence the open-read-close fallback.

'------------------------------------------------------------------------------


'--------------------------------------
' Properties
'--------------------------------------
'
' UID                                   String                              Read-Only   : generated identifier, opaque, dev-visible only
' Role                                  peOBJ_MXTPES_LIBROLES                    Read-Only   : PRODUCT, USER or REFERENCE - who may write to it
' Folder                                String                              Read-Only   : the folder, trailing separator included
' FileName                              String                              Read-Only   : the file name
' FullPath                              String                              Read-Only   : Folder & FileName
' ReleaseVersion                        String                              Read-Only   : the release the build stamped (MxLibTech row 4) ; "" when none
' IsLibrary                             Boolean                             Read-Only   : True when the file carries a marker
' Workbook                              Workbook                            Read-Only   : the workbook, opened hidden on demand
' IsOpen                                Boolean                             Read-Only   : True when open in this Excel session
' IsWritable                            Boolean                             Read-Only   : True when the library can actually be written to
' OpensReadOnly                         Boolean                             Read-Only   : shipped library in the User build - opened read-only by design
' Visible                               Boolean                             Read-Write  : window shown for hand editing
'--------------------------------------

'--------------------------------------
' Methods
'--------------------------------------
'
' Public  InitFromFile                  (ByVal sFolder As String, _
'                                        ByVal sFileName As String) As Boolean          : reads the marker without opening ; False when not a library
' Public  Stamp                         (ByVal eRole As peOBJ_MXTPES_LIBROLES)               : writes the marker sheet, minting the UID once
' Public  SheetByCodeName               (ByVal sCodeName As String) As Worksheet        : a sheet of this library, by codename ; Nothing when absent
' Public  SheetByName                   (ByVal sSheetName As String) As Worksheet       : a sheet of this library, by tab name
' Public  SheetsOfType                  (ByVal eSheetType _
'                                           As peOBJ_MTYPES_SHTTYPES) As Collection     : the sheets of a type held by this library
' Public  ReadCell                      (ByVal sSheetName As String, _
'                                        ByVal lRow As Long, _
'                                        ByVal lCol As Long) As Variant                 : one cell, without opening when possible
' Public  ReadRange                     (ByVal sSheetName As String, _
'                                        ByVal lRow1 As Long, _
'                                        ByVal lRow2 As Long, _
'                                        ByVal lCol As Long, _
'                                        ByVal bIgnoreEmpty As Boolean) As String       : a column slice of the library, in one read ; opens read-only when Excel 4.0 is refused
' Private RangeOfWorkbook               (ByVal oWorkbook As Workbook, _
'                                        ByVal sSheetName As String, _
'                                        ByVal lRow1 As Long, ByVal lRow2 As Long, _
'                                        ByVal lCol As Long, _
'                                        ByVal bIgnoreEmpty As Boolean) As String       : a column slice of an open workbook
' Private OpenedRange                   (ByVal sSheetName As String, _
'                                        ByVal lRow1 As Long, ByVal lRow2 As Long, _
'                                        ByVal lCol As Long, _
'                                        ByVal bIgnoreEmpty As Boolean) As String       : a column slice read by opening the file read-only, events off
' Public  SaveLibrary                   ()                                              : persists ; no-op when closed, raises when read-only
' Public  CloseLibrary                  ()                                              : saves what really changed, then closes silently
' Private NewUID                        () As String                                    : a new identifier, pure VBA
' Private ToBase36                      (ByVal lValue As Long) As String                : a positive Long in base 36
'
'--------------------------------------

Option Explicit

'---- Class constants
'     Marker sheet : a sheet and not a document property, because a cell is readable without opening the workbook.
'     Addressed by its visible name
'     Those constants are twinned with those in mxMapsLibraries : both modules that read the marker hold their own copy
'     Any change here must be mirrored there
Private Const csLIBTECH_SHEET        As String = "MxLibTech"
Private Const csLIBRARY_SCHEMA       As String = "1"
Private Const csROLE_PRODUCT         As String = "PRODUCT"
Private Const csROLE_USER            As String = "USER"
Private Const csROLE_REFERENCE       As String = "REFERENCE"

'     MxLibTech layout : column A, one value per row
Private Const clLIBTECH_ROW_UID      As Long = 1
Private Const clLIBTECH_ROW_ROLE     As Long = 2
Private Const clLIBTECH_ROW_SCHEMA   As Long = 3
Private Const clLIBTECH_ROW_VERSION  As Long = 4        'Twin of xdevBuildAddIn.clLIBTECH_ROW_VERSION, which writes it

'     Test switch, False in every build : True skips the Excel 4.0 read so ReadRange takes its opening
'     fallback - the only way to exercise it, since the refusal cannot be caused on a dev machine
Private Const cbDEBUG_FORCEOPENFALLBACK As Boolean = False

'---- Class variables
Private cpUID           As String
Private cpReleaseVersion As String
Private cpRole          As peOBJ_MXTPES_LIBROLES
Private cpFolder        As String
Private cpFileName      As String


'----------------------------------------------------------
' Properties
'----------------------------------------------------------

Public Property Get UID() As String
    UID = cpUID
End Property

Public Property Get Role() As peOBJ_MXTPES_LIBROLES
    Role = cpRole
End Property

Public Property Get Folder() As String
    Folder = cpFolder
End Property

Public Property Get FileName() As String
    FileName = cpFileName
End Property

Public Property Get FullPath() As String
    FullPath = cpFolder & cpFileName
End Property

Public Property Get ReleaseVersion() As String
    ReleaseVersion = cpReleaseVersion
End Property

Public Property Get IsLibrary() As Boolean
    IsLibrary = (Len(cpUID) > 0)
End Property

'----------------------------------------------------------
'-- Purpose       : The workbook, opened hidden on demand and resolved fresh
'-- Prerequisites : Me>InitFromFile has run
'-- Invoked       : Me (8 procedures) ; mxMapsLibraries (10 procedures) ;
'                   mxMapsTranslationAuthoring>CreateTranslationMatrix
'-- Returns       : the workbook, Nothing when the file is gone
'-- N.B           : matched on full path among the open workbooks, never on name : two files
'                   of the same name in different folders are two different libraries.
'                   Opened with its window hidden - not as an add-in : the sheets must stay
'                   reachable. Hiding a window marks the workbook dirty, so Saved is
'                   reasserted : nothing of substance changed
'----------------------------------------------------------
Public Property Get Workbook() As Workbook

    On Error GoTo ErrH:

Dim oWorkbook       As Workbook
Dim bScreenUpdating As Boolean
Dim bEnableEvents   As Boolean

'---- captured on entry, before anything can raise : the handler restores them unconditionally,
'     so they must already hold the caller's state even on an early failure
    bScreenUpdating = Application.ScreenUpdating
    bEnableEvents = Application.EnableEvents

    For Each oWorkbook In Application.Workbooks
        If StrComp(oWorkbook.FullName, Me.FullPath, vbTextCompare) = 0 Then
            Set Workbook = oWorkbook
            Exit Property
        End If
    Next oWorkbook

    If Len(Dir$(Me.FullPath)) = 0 Then Exit Property

    Application.ScreenUpdating = False
    '-- events silenced : opening a library fires WorkbookActivate, whose handler asks for the
    '   map sources - which is how it comes back here. Saved and restored, never forced back
    '   to True : a caller may already have suspended them (shapes watcher, import) and would
    '   see them switched back on in the middle of its own work
    Application.EnableEvents = False

    #If mxDEBUG = 1 Then
    Debug.Print "LIB OPEN " & Me.FileName
    #End If

    Set Workbook = Application.Workbooks.Open(Me.FullPath, UpdateLinks:=0, ReadOnly:=Me.OpensReadOnly)
    Workbook.Windows(1).Visible = False
    Workbook.Saved = True

    Application.EnableEvents = bEnableEvents
    Application.ScreenUpdating = bScreenUpdating
    Exit Property

ErrH:
    Dim lErrNumber As Long, sErrSource As String, sErrDescription As String, lErrLine As Long
    lErrNumber = Err.Number: sErrSource = Err.Source: sErrDescription = Err.Description: lErrLine = Erl
    On Error Resume Next
    Application.EnableEvents = bEnableEvents
    Application.ScreenUpdating = bScreenUpdating
    On Error GoTo 0
    fmodErrors_RaiseError lErrNumber, sErrSource, "mxMapsLibrary.Workbook", sErrDescription, lErrLine
    
End Property

'----------------------------------------------------------
'-- Purpose       : True when the library is already open in this Excel session
'-- Prerequisites : none
'-- Invoked       : Me>CloseLibrary, >IsWritable, >SaveLibrary, >Visible ;
'                   mxMapsLibraries>HideLibraryAfterEditing, >LibrariesVisible, >LibraryOfSheet,
'                   >OpenLibraries, >SaveAllLibraries, >SheetsOfTypeAcrossLibraries, >ShowLibraryForEditing ;
'                   mxMapsLocalizer>GetMapAvailableLanguages
'-- Returns       : True when open
'-- N.B           : never opens anything - this is the predicate a ribbon refresh may call
'----------------------------------------------------------
Public Property Get IsOpen() As Boolean

    On Error GoTo ErrH:

Dim oWorkbook As Workbook

    For Each oWorkbook In Application.Workbooks
        If StrComp(oWorkbook.FullName, Me.FullPath, vbTextCompare) = 0 Then
            IsOpen = True
            Exit Property
        End If
    Next oWorkbook

    Exit Property

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsLibrary.IsOpen", Err.Description, Erl

End Property

'----------------------------------------------------------
'-- Purpose       : True when this library can actually be written to
'-- Prerequisites : none
'-- Invoked       : mmodCustomRibbon>RCbLibraryGetLabel, >RCbSaveLibraryGetVisible ;
'                   mxMapsGroupsListSheet>SaveGroupsListCopy, >StartGroupsListModification ;
'                   mxMapsLibraries>HideLibraryAfterEditing ; mxMapSourceSheet>FinalizeMapSource
'-- Returns       : False when the file carries the read-only attribute, or when it is already
'                   open read-only (locked by another user or another Excel instance)
'-- N.B           : checked before writing, never after : a read-only workbook accepts every change in
'                   memory and only refuses the save. When the library is closed, the file attribute is
'                   read without opening anything
'----------------------------------------------------------
Public Property Get IsWritable() As Boolean

    On Error GoTo ErrH:

    If Me.IsOpen Then
        IsWritable = Not Me.Workbook.ReadOnly
        Exit Property
    End If

    '-- absent file : nothing blocks creating it
    If Len(Dir$(Me.FullPath)) = 0 Then
        IsWritable = True
        Exit Property
    End If

    IsWritable = ((GetAttr(Me.FullPath) And vbReadOnly) = 0)

    Exit Property

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsLibrary.IsWritable", Err.Description, Erl

End Property


''''''''''''''
' OpensReadOnly
''''''''''''''
'-- N.B           : the libraries shipped with the add-in are opened read-only in the User build : nothing
'                   may rewrite them, the hashes stamped at build rely on it
'                   (mxMapsInstallation>VerifyInstallation). The dev build writes into them. An unreadable
'                   role (0) is not a shipped one
Public Property Get OpensReadOnly() As Boolean
    OpensReadOnly = (cpRole = peOBJ_MXTPES_LIBROLE_PRODUCT Or cpRole = peOBJ_MXTPES_LIBROLE_REFERENCE) _
                    And Not ThisWorkbook.IsDevBuild
End Property

'----------------------------------------------------------
'-- Purpose       : Shows or hides the library window, for hand inspection and editing
'-- Prerequisites : none
'-- Invoked       : mxMapsLibraries>HideLibraryAfterEditing, >LibrariesVisible, >ShowLibraryForEditing
'-- Args          : bVisible - True shows the window (opening the file if needed)
'-- N.B           : toggling a window marks the workbook dirty. Saved is read before the
'                   toggle and reasserted after, so the toggle alone never makes Excel offer
'                   to save an untouched library - while a real hand edit still does
'----------------------------------------------------------
Public Property Let Visible(ByVal bVisible As Boolean)

    On Error GoTo ErrH:

Dim oWorkbook As Workbook
Dim bWasSaved As Boolean

    Dim mxShtSwitchHold As mxMapsSheetSwitchByCodeHold
    Set mxShtSwitchHold = ThisWorkbook.Maps.BeginSheetSwitchByCodeHold

    If Not bVisible Then
        If Not Me.IsOpen Then Exit Property      'hiding a closed library is a no-op
    End If

    Set oWorkbook = Me.Workbook
    If oWorkbook Is Nothing Then Exit Property
    If oWorkbook.Windows.Count = 0 Then Exit Property

    bWasSaved = oWorkbook.Saved
    oWorkbook.Windows(1).Visible = bVisible
    If bWasSaved Then oWorkbook.Saved = True

    Exit Property

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsLibrary.Visible", Err.Description, Erl

End Property

'----------------------------------------------------------
'-- Purpose       : True when the library window is currently showing
'-- Prerequisites : none
'-- Invoked       : mxMapsLibraries>LibrariesVisible, >ShowLibraryForEditing
'-- Returns       : the window state ; False when the library is closed
'-- N.B           : never opens a library just to answer - a closed one is not visible
'----------------------------------------------------------
Public Property Get Visible() As Boolean

    On Error GoTo ErrH:

Dim oWorkbook As Workbook

    If Not Me.IsOpen Then Exit Property

    Set oWorkbook = Me.Workbook
    If oWorkbook Is Nothing Then Exit Property
    If oWorkbook.Windows.Count = 0 Then Exit Property

    Visible = oWorkbook.Windows(1).Visible

    Exit Property

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsLibrary.Visible", Err.Description, Erl

End Property


'----------------------------------------------------------
' Methods
'----------------------------------------------------------

'----------------------------------------------------------
'-- Purpose       : Fills this instance from a candidate file, without opening it
'-- Prerequisites : none
'-- Invoked       : mxMapsLibraries>CreateLibrary, >DefaultUserLibrary, >Discover,
'                   >RegisteredFolders, >SheetByFullKey
'-- Args          : sFolder   - the folder, with or without trailing separator
'                   sFileName - the file name
'-- Returns       : True when the file is a library, False when it carries no marker
'-- N.B           : the whole point of the marker being in a cell : the candidate is probed
'                   without being opened, so scanning a folder costs nothing. A file that
'                   answers False is simply not a library - that is not an error
'----------------------------------------------------------
Public Function InitFromFile(ByVal sFolder As String, ByVal sFileName As String) As Boolean

    On Error GoTo ErrH:

    If Right$(sFolder, 1) <> Application.PathSeparator Then sFolder = sFolder & Application.PathSeparator
    cpFolder = sFolder
    cpFileName = sFileName
    cpUID = vbNullString
    cpRole = 0
    cpReleaseVersion = vbNullString
    
    '-- the whole marker in one read, blanks kept in place so the row positions hold.
    '   ReadRange never opens the file : probing a candidate must not, since a folder
    '   holds working workbooks too and opening one fires the app events
    Dim asMarker() As String
    asMarker = Split(Me.ReadRange(csLIBTECH_SHEET, clLIBTECH_ROW_UID, clLIBTECH_ROW_VERSION, 1, False), ThisWorkbook.PROJECTFIELDSPLITTER)
    If UBound(asMarker) < clLIBTECH_ROW_ROLE - clLIBTECH_ROW_UID Then Exit Function

    cpUID = Trim$(asMarker(clLIBTECH_ROW_UID - clLIBTECH_ROW_UID))
    If Len(cpUID) = 0 Then Exit Function

    Select Case Trim$(asMarker(clLIBTECH_ROW_ROLE - clLIBTECH_ROW_UID))
        Case csROLE_PRODUCT:   cpRole = peOBJ_MXTPES_LIBROLE_PRODUCT
        Case csROLE_USER:      cpRole = peOBJ_MXTPES_LIBROLE_USER
        Case csROLE_REFERENCE: cpRole = peOBJ_MXTPES_LIBROLE_REFERENCE
    End Select

    '-- the release version, in the same read. A closed empty cell reads 0 on the per-cell
    '   fallback (ReadCell) : a version is never "0", so that is "none"
    If UBound(asMarker) >= clLIBTECH_ROW_VERSION - clLIBTECH_ROW_UID Then _
        cpReleaseVersion = Trim$(asMarker(clLIBTECH_ROW_VERSION - clLIBTECH_ROW_UID))
    If cpReleaseVersion = "0" Then cpReleaseVersion = vbNullString

    InitFromFile = True

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsLibrary.InitFromFile", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Writes the marker sheet, minting the UID the first time
'-- Prerequisites : the workbook is writable
'-- Invoked       : mxMapsLibraries>CreateLibrary
'-- Args          : eRole - PRODUCT, USER or REFERENCE
'-- N.B           : the UID is minted once and never rewritten : it is what map backups point
'                   at, so re-stamping an already marked library would orphan every map built
'                   on it. The sheet is xlSheetVeryHidden - out of the way, not secret
'----------------------------------------------------------
Public Sub Stamp(ByVal eRole As peOBJ_MXTPES_LIBROLES)

    On Error GoTo ErrH:

Dim oWorkbook   As Workbook
Dim oSheet      As Worksheet

    Set oWorkbook = Me.Workbook
    If oWorkbook Is Nothing Then Exit Sub

    On Error Resume Next
    Set oSheet = oWorkbook.Worksheets(csLIBTECH_SHEET)
    On Error GoTo ErrH:

    If oSheet Is Nothing Then
        Set oSheet = oWorkbook.Worksheets.Add(AFTER:=oWorkbook.Worksheets(oWorkbook.Worksheets.Count))
        oSheet.Name = csLIBTECH_SHEET
    End If

    If Len(CStr(oSheet.Cells(clLIBTECH_ROW_UID, 1).Value2)) = 0 Then _
        oSheet.Cells(clLIBTECH_ROW_UID, 1).Value = NewUID()

    Select Case eRole
        Case peOBJ_MXTPES_LIBROLE_PRODUCT:   oSheet.Cells(clLIBTECH_ROW_ROLE, 1).Value = csROLE_PRODUCT
        Case peOBJ_MXTPES_LIBROLE_REFERENCE: oSheet.Cells(clLIBTECH_ROW_ROLE, 1).Value = csROLE_REFERENCE
        Case Else:                      oSheet.Cells(clLIBTECH_ROW_ROLE, 1).Value = csROLE_USER
    End Select
    oSheet.Cells(clLIBTECH_ROW_SCHEMA, 1).Value = csLIBRARY_SCHEMA
    oSheet.Visible = xlSheetVeryHidden

    '-- the instance knows what it just wrote
    cpUID = CStr(oSheet.Cells(clLIBTECH_ROW_UID, 1).Value2)
    cpRole = eRole

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsLibrary.Stamp", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : One cell of this library, read without opening it when possible
'-- Prerequisites : none
'-- Invoked       : Me>ReadRange ; mxMapsLibraries>ReadUserSetting
'-- Args          : sSheetName - the sheet, by visible name ; lRow / lCol - the cell
'-- Returns       : the value, Empty when unreadable (missing file, missing sheet)
'-- N.B           : three paths, in order. Already open : the object is read. Closed : ExecuteExcel4Macro,
'                   which opens nothing ; the apostrophes of the path are doubled. Blocked by policy : the
'                   file is opened hidden, read and closed. Never raises on a missing file : probing a
'                   candidate that is not a library is the normal case
'----------------------------------------------------------
Public Function ReadCell( _
    ByVal sSheetName As String, ByVal lRow As Long, ByVal lCol As Long, _
    Optional ByVal bAllowOpen As Boolean = True) As Variant
    
    On Error GoTo ErrH:

Dim oWorkbook   As Workbook
Dim sRef        As String
Dim vValue      As Variant

'---- 1. already open : no trickery needed
    For Each oWorkbook In Application.Workbooks
        If StrComp(oWorkbook.FullName, Me.FullPath, vbTextCompare) = 0 Then
            On Error Resume Next
            ReadCell = oWorkbook.Worksheets(sSheetName).Cells(lRow, lCol).Value2
            On Error GoTo ErrH:
            Exit Function
        End If
    Next oWorkbook

    If Len(Dir$(Me.FullPath)) = 0 Then Exit Function

'---- 2. closed : Excel 4.0 reference, no open at all
    sRef = "'" & Replace(cpFolder, "'", "''") & "[" & cpFileName & "]" & sSheetName & "'!R" & lRow & "C" & lCol
    On Error Resume Next
    vValue = Application.ExecuteExcel4Macro(sRef)
    On Error GoTo ErrH:
    If Not IsEmpty(vValue) Then
        If Not IsError(vValue) Then
            If CStr(vValue) <> "0" Then
                ReadCell = vValue
                Exit Function
            End If
        End If
    End If

'---- 3. XLM blocked by policy, or unreadable : open hidden, read, close. Never taken while probing a
'     candidate (bAllowOpen:=False) : opening a workbook fires WorkbookActivate, whose handler probes the
'     candidates again, an endless loop. Events are silenced for the same reason
    If Not bAllowOpen Then Exit Function

    Application.ScreenUpdating = False
    Application.EnableEvents = False
    On Error Resume Next
    Set oWorkbook = Application.Workbooks.Open(Me.FullPath, UpdateLinks:=0, ReadOnly:=True)
    If Not oWorkbook Is Nothing Then
        ReadCell = oWorkbook.Worksheets(sSheetName).Cells(lRow, lCol).Value2
        oWorkbook.Close SaveChanges:=False
    End If
    On Error GoTo ErrH:
    Application.EnableEvents = True
    Application.ScreenUpdating = True

    Exit Function

ErrH:
    Dim lErrN As Long, sErrSrc As String, sErrDesc As String, lErrLine As Long
    lErrN = Err.Number: sErrSrc = Err.Source: sErrDesc = Err.Description: lErrLine = Erl
    On Error Resume Next
    Application.EnableEvents = True
    Application.ScreenUpdating = True
    On Error GoTo 0
    fmodErrors_RaiseError lErrN, sErrSrc, "mxMapsLibrary.ReadCell", sErrDesc, lErrLine

End Function

'----------------------------------------------------------
'-- Purpose       : A column slice of this library, joined into one string, in one read
'-- Prerequisites : none
'-- Invoked       : Me>InitFromFile ; mxMapsLibraries>RegisteredFolders
'-- Args          : sSheetName     - the sheet, by visible name
'                   lRow1 / lRow2  - the row range ; lCol - the column
'                   bIgnoreEmpty   - TEXTJOIN semantics : True drops the blanks (a list),
'                                    False keeps their place (a fixed layout)
'-- Returns       : the values joined by csREAD_SPLITTER, "" when unreadable
'-- N.B           : ExecuteExcel4Macro evaluates any worksheet expression on a closed file, so TEXTJOIN
'                   reads a whole range in a single call ; an error value (TEXTJOIN unknown before Excel
'                   2019) keeps the per-cell read
'-- N.B           : when the call itself fails, the file is opened read-only, read and closed : Excel 4.0
'                   blocked by policy or by an antivirus, or a path that the external reference cannot
'                   express (a bracket in a folder name)
'-- N.B           : the opening fallback runs with events off, against the loop described in Me>ReadCell.
'                   mxMapsLibraries>Discover also guards its own reentrance : EnableEvents does not
'                   silence the ribbon callbacks
'----------------------------------------------------------
Public Function ReadRange( _
    ByVal sSheetName As String, ByVal lRow1 As Long, ByVal lRow2 As Long, _
    ByVal lCol As Long, ByVal bIgnoreEmpty As Boolean) As String

    On Error GoTo ErrH:

Dim oWorkbook   As Workbook
Dim sRef        As String
Dim sValue      As String
Dim vValue      As Variant
Dim lRow        As Long
Dim lXlmErr     As Long

'---- 1. already open : read the object, no trickery
    For Each oWorkbook In Application.Workbooks
        If StrComp(oWorkbook.FullName, Me.FullPath, vbTextCompare) = 0 Then
            ReadRange = RangeOfWorkbook(oWorkbook, sSheetName, lRow1, lRow2, lCol, bIgnoreEmpty)
            Exit Function
        End If
    Next oWorkbook

    If Len(Dir$(Me.FullPath)) = 0 Then Exit Function

'---- 2. closed : one Excel 4.0 call for the whole slice
    If cbDEBUG_FORCEOPENFALLBACK Then
        lXlmErr = -1
    Else
        sRef = "TEXTJOIN(""" & ThisWorkbook.PROJECTFIELDSPLITTER & """," & IIf(bIgnoreEmpty, "TRUE", "FALSE") & _
               ",'" & Replace(cpFolder, "'", "''") & "[" & cpFileName & "]" & sSheetName & _
               "'!R" & lRow1 & "C" & lCol & ":R" & lRow2 & "C" & lCol & ")"
        On Error Resume Next
        vValue = Application.ExecuteExcel4Macro(sRef)
        lXlmErr = Err.Number
        On Error GoTo ErrH:
    End If
    If lXlmErr = 0 And Not IsEmpty(vValue) Then
        If Not IsError(vValue) Then
            ReadRange = CStr(vValue)
            Exit Function
        End If
    End If

'---- 3. the Excel 4.0 call itself failed : open read-only, events off, read, close
    If lXlmErr <> 0 Then
        ReadRange = OpenedRange(sSheetName, lRow1, lRow2, lCol, bIgnoreEmpty)
        Exit Function
    End If

'---- 4. no TEXTJOIN (Excel < 2019) : one call per row, still without opening
    For lRow = lRow1 To lRow2
        sValue = CStr(Me.ReadCell(sSheetName, lRow, lCol, False))
        If Len(sValue) > 0 Or Not bIgnoreEmpty Then _
            ReadRange = ReadRange & IIf(Len(ReadRange) > 0, ThisWorkbook.PROJECTFIELDSPLITTER, vbNullString) & sValue
    Next lRow

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsLibrary.ReadRange", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : A column slice of an open workbook, joined into one string
'-- Prerequisites : oWorkbook is open
'-- Invoked       : Me>ReadRange, >OpenedRange
'-- Args          : oWorkbook - the workbook ; the others as ReadRange
'-- Returns       : the values joined by the project field splitter ; "" when the sheet is absent
'-- N.B           : the Resume Next covers the reads only : an absent sheet is a file that is not a
'                   library, a normal answer while probing candidates
'----------------------------------------------------------
Private Function RangeOfWorkbook( _
    ByVal oWorkbook As Workbook, ByVal sSheetName As String, ByVal lRow1 As Long, ByVal lRow2 As Long, _
    ByVal lCol As Long, ByVal bIgnoreEmpty As Boolean) As String

    On Error GoTo ErrH:

Dim sValue  As String
Dim lRow    As Long

    On Error Resume Next
    For lRow = lRow1 To lRow2
        sValue = vbNullString
        sValue = CStr(oWorkbook.Worksheets(sSheetName).Cells(lRow, lCol).Value2)
        If Len(sValue) > 0 Or Not bIgnoreEmpty Then _
            RangeOfWorkbook = RangeOfWorkbook & IIf(Len(RangeOfWorkbook) > 0, ThisWorkbook.PROJECTFIELDSPLITTER, vbNullString) & sValue
    Next lRow
    On Error GoTo ErrH:

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsLibrary.RangeOfWorkbook", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : A column slice read by opening the file : read-only, events off, closed again
'-- Prerequisites : the file exists and is not open in this Excel
'-- Invoked       : Me>ReadRange, when the Excel 4.0 call is refused
'-- Args          : as ReadRange
'-- Returns       : the values joined by the project field splitter ; "" when the sheet is absent
'-- N.B           : closed again at once, never kept : a user library kept open read-only could not
'                   be written afterwards. The cost - an open per probe, 20 MB for the product
'                   library - is only paid where Excel 4.0 is refused.
'                   EnableEvents and ScreenUpdating are captured on entry and restored in both
'                   exits : a caller may have suspended them
'----------------------------------------------------------
Private Function OpenedRange( _
    ByVal sSheetName As String, ByVal lRow1 As Long, ByVal lRow2 As Long, _
    ByVal lCol As Long, ByVal bIgnoreEmpty As Boolean) As String

Dim oWorkbook       As Workbook
Dim bEnableEvents   As Boolean
Dim bScreenUpdating As Boolean

    bEnableEvents = Application.EnableEvents
    bScreenUpdating = Application.ScreenUpdating

    On Error GoTo ErrH:

    Application.ScreenUpdating = False
    Application.EnableEvents = False

    Set oWorkbook = Application.Workbooks.Open(Me.FullPath, UpdateLinks:=0, ReadOnly:=True)
    OpenedRange = RangeOfWorkbook(oWorkbook, sSheetName, lRow1, lRow2, lCol, bIgnoreEmpty)
    oWorkbook.Close SaveChanges:=False
    Set oWorkbook = Nothing

    Application.EnableEvents = bEnableEvents
    Application.ScreenUpdating = bScreenUpdating

    Exit Function

ErrH:
    Dim lErrN As Long, sErrSrc As String, sErrDesc As String, lErrLine As Long
    lErrN = Err.Number: sErrSrc = Err.Source: sErrDesc = Err.Description: lErrLine = Erl
    On Error Resume Next
    If Not oWorkbook Is Nothing Then oWorkbook.Close SaveChanges:=False
    Application.EnableEvents = bEnableEvents
    Application.ScreenUpdating = bScreenUpdating
    On Error GoTo 0
    fmodErrors_RaiseError lErrN, sErrSrc, "mxMapsLibrary.OpenedRange", sErrDesc, lErrLine

End Function

'----------------------------------------------------------
'-- Purpose       : A sheet of this library, by codename
'-- Prerequisites : none
'-- Invoked       : mxMapsLibraries>SheetByCodeName, >SheetByFullKey, >SheetByKey ; mxMapSourceSheet>FinalizeMapSource
'-- Args          : sCodeName - the sheet codename
'-- Returns       : the worksheet, Nothing when this library does not hold it
'-- N.B           : Tolerant by contract : a codename is unique within one workbook only, so
'                   asking a library whether it holds one is a set query, not an identity
'                   resolution - the loud version belongs to the collection
'----------------------------------------------------------
Public Function SheetByCodeName(ByVal sCodeName As String) As Worksheet

    On Error GoTo ErrH:

Dim oWorkbook   As Workbook
Dim oSheet      As Worksheet

    If Len(sCodeName) = 0 Then Exit Function
    Set oWorkbook = Me.Workbook
    If oWorkbook Is Nothing Then Exit Function

    For Each oSheet In oWorkbook.Worksheets
        If StrComp(oSheet.CodeName, sCodeName, vbTextCompare) = 0 Then
            Set SheetByCodeName = oSheet
            Exit Function
        End If
    Next oSheet

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsLibrary.SheetByCodeName", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : A sheet of this library, by visible tab name
'-- Prerequisites : none
'-- Invoked       : mxMapsLibraries>SheetByName
'-- Args          : sSheetName - the tab name
'-- Returns       : the worksheet, Nothing when this library does not hold it
'-- N.B           : prefer SheetByCodeName : a tab name is renamed by the user at will. This
'                   one serves the paths not yet converted to the codename identity
'----------------------------------------------------------
Public Function SheetByName(ByVal sSheetName As String) As Worksheet

    On Error GoTo ErrH:

Dim oWorkbook   As Workbook
Dim oSheet      As Worksheet

    If Len(sSheetName) = 0 Then Exit Function
    Set oWorkbook = Me.Workbook
    If oWorkbook Is Nothing Then Exit Function

    For Each oSheet In oWorkbook.Worksheets
        If StrComp(oSheet.Name, sSheetName, vbTextCompare) = 0 Then
            Set SheetByName = oSheet
            Exit Function
        End If
    Next oSheet

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsLibrary.SheetByName", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : The sheets of a given type held by this library
'-- Prerequisites : none
'-- Invoked       : mxMapsLibraries>SheetsOfTypeAcrossLibraries
'-- Args          : eSheetType - the type to collect
'-- Returns       : a Collection of Worksheet, possibly empty
'-- N.B           : delegates the type predicate to mxMapsSheets, which owns the taxonomy.
'                   A library never holds a template : IsATemplateSheet is guarded on
'                   ThisWorkbook, so a "0000" serial in a library is a real sheet
'----------------------------------------------------------
Public Function SheetsOfType(ByVal eSheetType As peOBJ_MTYPES_SHTTYPES) As Collection

    On Error GoTo ErrH:

Dim oWorkbook As Workbook

    Set SheetsOfType = New Collection
    Set oWorkbook = Me.Workbook
    If oWorkbook Is Nothing Then Exit Function

    Set SheetsOfType = ThisWorkbook.Maps.MapsSheets.SheetsOfType(eSheetType, oWorkbook)

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsLibrary.SheetsOfType", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Persists this library after a write
'-- Prerequisites : none
'-- Invoked       : mxMapsLibraries>AddRegisteredFolder, >CreateLibrary, >MoveSheetToLibrary,
'                   >HideLibraryAfterEditing, >SaveAllLibraries, >SaveLibrary ;
'                   mmodCustomRibbon>RCbSaveLibrary ; mxMapsGroupsListSheet>SaveGroupsListCopy ;
'                   mxMapsTranslationAuthoring>CreateTranslationMatrix, >ImportTranslationMatrixToAddIn
'-- Args          : none
'-- N.B           : no-op when closed ; raises when read-only (another user holds it) - the caller must
'                   have checked before writing, not after
'----------------------------------------------------------
Public Sub SaveLibrary()

    On Error GoTo ErrH:

Dim oWorkbook As Workbook

    If Not Me.IsOpen Then Exit Sub
    Set oWorkbook = Me.Workbook
    If oWorkbook Is Nothing Then Exit Sub

'---- read-only is a loud failure. The sheets have already been copied in memory and Saved is
'     set to True elsewhere, so returning quietly here loses the whole import without a word
    If oWorkbook.ReadOnly Then _
        Err.Raise peERR_ERRHDL_CODENBR_LIBREADONLY, "mxMapsLibrary.SaveLibrary", _
            "The library is open read-only and cannot be written : " & Me.FullPath

    oWorkbook.Save

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsLibrary.SaveLibrary", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Saves what really changed, then closes silently
'-- Prerequisites : none
'-- Invoked       : mxMapsLibraries>CloseLibraries
'-- Args          : none
'----------------------------------------------------------
Public Sub CloseLibrary()

    On Error GoTo ErrH:

Dim oWorkbook As Workbook

    Dim mxShtSwitchHold As mxMapsSheetSwitchByCodeHold
    Set mxShtSwitchHold = ThisWorkbook.Maps.BeginSheetSwitchByCodeHold
    
    If Not Me.IsOpen Then Exit Sub
    Set oWorkbook = Me.Workbook
    If oWorkbook Is Nothing Then Exit Sub

    If Not oWorkbook.Saved And Not oWorkbook.ReadOnly Then oWorkbook.Save
    oWorkbook.Close SaveChanges:=False

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsLibrary.CloseLibrary", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : A new library identifier, unique in practice
'-- Prerequisites : none
'-- Invoked       : Me>Stamp
'-- Args          : none
'-- Returns       : an opaque id, e.g. "MXL-K3F9A2-7QW4ZB"
'-- N.B           : built in pure VBA, no Scriptlet.TypeLib for compatibility reasons. Uniqueness only has
'                   to hold across the few libraries of one machine, not worldwide - a
'                   day-and-second stamp plus six random base-36 characters is ample
'----------------------------------------------------------
Private Function NewUID() As String

    On Error GoTo ErrH:

Dim dblStamp    As Double
Dim i           As Long

    Randomize
    dblStamp = (CDbl(Date) - CDbl(#1/1/2026#)) * 86400# + Timer

    NewUID = "MXL-" & ToBase36(CLng(dblStamp)) & "-"
    For i = 1 To 6
        NewUID = NewUID & ToBase36(CLng(Int(Rnd() * 36)))
    Next i

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsLibrary.NewUID", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : A positive Long written in base 36 (0-9 then A-Z)
'-- Prerequisites : lValue >= 0
'-- Invoked       : Me>NewUID
'-- Args          : lValue - the number to encode
'-- Returns       : its base-36 representation
'----------------------------------------------------------
Private Function ToBase36(ByVal lValue As Long) As String

    On Error GoTo ErrH:

Const csDIGITS  As String = "0123456789ABCDEFGHIJKLMNOPQRSTUVWXYZ"
Dim lRest       As Long

    If lValue = 0 Then ToBase36 = "0": Exit Function

    Do While lValue > 0
        lRest = lValue Mod 36
        ToBase36 = Mid$(csDIGITS, lRest + 1, 1) & ToBase36
        lValue = lValue \ 36
    Loop

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsLibrary.ToBase36", Err.Description, Erl

End Function
