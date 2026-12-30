Attribute VB_Name = "fmodFilesFunctions"
'******************************************************************************
' MapeXlsm project - (c) B. Chevrier
' SPDX-License-Identifier: LicenseRef-MapeXlsm-1.1
' Licensed under the MapeXlsm License 1.1
' https://mapexlsm.fr/licence
' Third-party notices : see the NOTICE file
'******************************************************************************

'------------------------------------------------------------------------------
'
' Module name   :   fmodFilesFunctions
' Purpose       :   file helpers - reading, and resolving the OS temp folder. The whole
'                   disk-read surface of the shipped add-in lives here
' Depends on    :   fmodErrorsFunctions
' N.B           :   The readers are Win32-free and COM-free (no FSO, no ADODB, no Declare) ;
'                   GetTempDir is the single exception, and its FSO call sits behind an #If Mac guard.
'
'------------------------------------------------------------------------------


'--------------------------------------
' Methods
'--------------------------------------
' Public  ReadWholeFile             (ByVal sPath As String) As String          : Whole-file read, byte for byte, no decoding
' Public  ReadFileUtf8              (ByVal sPath As String) As String          : Reads a UTF-8 file, manual decode, no ADODB
' Public  PickFileToOpen            (sFilter, sTitle, [sInitialFolder], _
'                                                 [bMultiSelect]) As Variant   : The one file-open dialog, opened on a given folder
' Public  FolderOfPath              (ByVal sPath As String) As String          : Folder of a full path, trailing separator kept
' Public  FileOfPath                (ByVal sPath As String) As String          : File name of a full path
' Private ChrU                      (ByVal lCodePoint As Long) As String       : Unicode code point to character
' Public  GetTempDir                () As String                               : OS temp folder, long path, no trailing separator
' Public  GetPersonalDir            () As String                               : the user's own MapeXlsm folder, trailing separator kept
'--------------------------------------

Option Explicit

'-- the folder of the user's own files, apart from the add-in : licence, personal library and settings
Private Const csPERSONAL_FOLDER     As String = "MapeXlsm"

'----------------------------------------------------------
'-- Purpose       : Whole-file read, Mac-safe (no FSO)
'-- Prerequisites : none
'-- Invoked       : public API
'-- Args          : sPath - full path of the file
'-- Returns       : the file content, empty when the file is empty
'-- N.B           : used for the SVG, which is pure ASCII : no decoding needed, and reading
'                   it byte for byte is what keeps a 34 MB file from taking minutes.
'                   Opening a file that does not exist creates it empty, so this returns ""
'                   silently - guard with Dir$ upstream when the absence must be fail-loud
'----------------------------------------------------------
Public Function ReadWholeFile(ByVal sPath As String) As String

    On Error GoTo ErrH:

Dim sContent    As String
Dim iFile       As Integer

    iFile = FreeFile
    Open sPath For Binary Access Read As #iFile
    If LOF(iFile) > 0 Then
        sContent = Space$(LOF(iFile))
        Get #iFile, 1, sContent
    End If
    Close #iFile

    ReadWholeFile = sContent

    Exit Function

ErrH:
    Dim lErrN As Long, sErrSrc As String, sErrDesc As String, lErrLine As Long
    lErrN = Err.Number: sErrSrc = Err.Source: sErrDesc = Err.Description: lErrLine = Erl
    On Error Resume Next: Close #iFile: On Error GoTo 0
    fmodErrors_RaiseError lErrN, sErrSrc, "fmodFilesFunctions.ReadWholeFile", sErrDesc, lErrLine

End Function

'----------------------------------------------------------
'-- Purpose       : Whole-file write, byte for byte, Mac-safe (no FSO)
'-- Prerequisites : the folder exists - see EnsureFolder
'-- Invoked       : public API
'-- Args          : sPath    - full path ; an existing file is replaced
'                   sContent - one character = one byte, as ReadWholeFile returns them
'-- N.B           : the twin of ReadWholeFile, and it must stay one : anything that re-encoded
'                   on the way out would break a signature computed over the bytes
'-- N.B           : the file is killed first. Binary mode overwrites in place, so writing a
'                   shorter content over a longer one would leave the old tail behind - and that
'                   tail would join the payload on the next read
'----------------------------------------------------------
Public Sub WriteWholeFile(ByVal sPath As String, ByVal sContent As String)

    On Error GoTo ErrH:

Dim iFile       As Integer
Dim abData()    As Byte
Dim i           As Long

    If Len(Dir$(sPath)) > 0 Then Kill sPath

    iFile = FreeFile
    Open sPath For Binary Access Write As #iFile
    If Len(sContent) > 0 Then
        ReDim abData(0 To Len(sContent) - 1)
        For i = 1 To Len(sContent)
            abData(i - 1) = CByte(AscW(Mid$(sContent, i, 1)) And &HFF&)
        Next i
        Put #iFile, 1, abData
    End If
    Close #iFile

    Exit Sub

ErrH:
    Dim lErrN As Long, sErrSrc As String, sErrDesc As String, lErrLine As Long
    lErrN = Err.Number: sErrSrc = Err.Source: sErrDesc = Err.Description: lErrLine = Erl
    On Error Resume Next: Close #iFile: On Error GoTo 0
    fmodErrors_RaiseError lErrN, sErrSrc, "fmodFilesFunctions.WriteWholeFile", sErrDesc, lErrLine

End Sub

'----------------------------------------------------------
'-- Purpose       : Reads a whole file as bytes, cross-platform : no FSO, no ADODB, no COM
'-- Prerequisites : the file exists - guard with Dir$ upstream when its absence must be fail-loud
'-- Invoked       : public API
'-- Args          : sPath - full path of the file
'-- Returns       : the bytes, 0-based ; an unallocated array when the file is empty
'-- N.B           : opened shared : a library Excel holds open (hidden, read-write) must stay
'                   readable - a read that asked to lock others out would fail on it.
'                   Opening a file that does not exist creates it empty, hence the prerequisite
'----------------------------------------------------------
Public Function ReadFileBytes(ByVal sPath As String) As Byte()

    On Error GoTo ErrH:

Dim abBytes()   As Byte
Dim iFile       As Integer

    iFile = FreeFile
    Open sPath For Binary Access Read Shared As #iFile
    If LOF(iFile) > 0 Then
        ReDim abBytes(0 To LOF(iFile) - 1)
        Get #iFile, 1, abBytes
    End If
    Close #iFile

    ReadFileBytes = abBytes

    Exit Function

ErrH:
    Dim lErrN As Long, sErrSrc As String, sErrDesc As String, lErrLine As Long
    lErrN = Err.Number: sErrSrc = Err.Source: sErrDesc = Err.Description: lErrLine = Erl
    On Error Resume Next: Close #iFile: On Error GoTo 0
    fmodErrors_RaiseError lErrN, sErrSrc, "fmodFilesFunctions.ReadFileBytes", sErrDesc, lErrLine

End Function

'----------------------------------------------------------
'-- Purpose       : Reads a UTF-8 file cross-platform : binary bytes plus a manual decode, no ADODB and no COM
'-- Prerequisites : none
'-- Invoked       : public API
'-- Args          : sPath - full path of the file
'-- Returns       : the decoded content
'-- N.B           : the decoded characters are written into a pre-allocated buffer through
'                   Mid$ : growing a String by concatenation inside the loop is O(n^2) and
'                   hangs on multi-MB files.
'                   Opening a file that does not exist creates it empty, so this returns ""
'                   silently - guard with Dir$ upstream when the absence must be fail-loud
'----------------------------------------------------------
Public Function ReadFileUtf8(ByVal sPath As String) As String

    On Error GoTo ErrH:

Dim abBytes()   As Byte

    '-- an empty file gives an unallocated array, which Utf8BytesToString answers "" on
    abBytes = ReadFileBytes(sPath)
    ReadFileUtf8 = Utf8BytesToString(abBytes)

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "fmodFilesFunctions.ReadFileUtf8", Err.Description, Erl

End Function


'----------------------------------------------------------
'-- Purpose       : UTF-8 bytes -> VBA text, cross-platform : no ADODB, no COM
'-- Prerequisites : none
'-- Invoked       : public API
'-- Args          : abBytes - the encoded bytes ; a leading BOM is skipped
'-- Returns       : the decoded text ; a stray byte is skipped rather than guessed at
'-- N.B           : one decoder for two callers : a file (Me>ReadFileUtf8), and the licence, whose bytes
'                   are already in memory
'-- N.B           : the decoded characters are written into a pre-allocated buffer through
'                   Mid$ : growing a String by concatenation inside the loop is O(n^2) and
'                   hangs on multi-MB files
'----------------------------------------------------------
Public Function Utf8BytesToString(ByRef abBytes() As Byte) As String

    On Error GoTo ErrH:

Dim i As Long, lLast As Long, lCodePoint As Long, lPos As Long
Dim sBuffer As String

    On Error Resume Next
    lLast = UBound(abBytes)
    If Err.Number <> 0 Then Err.Clear: Exit Function
    On Error GoTo ErrH:

    If lLast >= 2 Then
        If abBytes(0) = &HEF And abBytes(1) = &HBB And abBytes(2) = &HBF Then i = 3      'skips the UTF-8 BOM
    End If

    sBuffer = Space$(lLast + 2)             'decoded chars <= bytes read (a 4-byte sequence gives 2 chars)
    lPos = 0

    Do While i <= lLast

        lCodePoint = -1

        Select Case True

            Case abBytes(i) < &H80                                                       '1 byte (ASCII)
                lCodePoint = abBytes(i): i = i + 1

            Case (abBytes(i) And &HE0) = &HC0                                            '2 bytes
                lCodePoint = (CLng(abBytes(i)) And &H1F) * &H40& _
                           Or (abBytes(i + 1) And &H3F)
                i = i + 2

            Case (abBytes(i) And &HF0) = &HE0                                            '3 bytes
                lCodePoint = (CLng(abBytes(i)) And &HF) * &H1000& _
                           Or (CLng(abBytes(i + 1)) And &H3F) * &H40& _
                           Or (abBytes(i + 2) And &H3F)
                i = i + 3

            Case (abBytes(i) And &HF8) = &HF0                                            '4 bytes : surrogate pair
                lCodePoint = (CLng(abBytes(i)) And &H7) * &H40000 _
                           Or (CLng(abBytes(i + 1)) And &H3F) * &H1000& _
                           Or (CLng(abBytes(i + 2)) And &H3F) * &H40& _
                           Or (abBytes(i + 3) And &H3F)
                lCodePoint = lCodePoint - &H10000
                lPos = lPos + 1: Mid$(sBuffer, lPos, 1) = ChrU(&HD800& Or (lCodePoint \ &H400&))
                lPos = lPos + 1: Mid$(sBuffer, lPos, 1) = ChrU(&HDC00& Or (lCodePoint And &H3FF&))
                i = i + 4: lCodePoint = -1

            Case Else
                i = i + 1                                                               'stray byte : skipped

        End Select

        If lCodePoint >= 0 Then lPos = lPos + 1: Mid$(sBuffer, lPos, 1) = ChrU(lCodePoint)

    Loop
    
    Utf8BytesToString = Left$(sBuffer, lPos)

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "fmodFilesFunctions.Utf8BytesToString", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : The one file-open dialog of the add-in : opens it on a given folder, and
'                   leaves the current directory where it found it
'-- Prerequisites : none
'-- Invoked       : public API
'-- Args          : sFilter        - GetOpenFilename filter, e.g. "SVG (*.svg),*.svg"
'                   sTitle         - the dialog title
'                   sInitialFolder - the folder to open on ; "" leaves the choice to Excel
'                   bMultiSelect   - True to allow several files
'-- Returns       : GetOpenFilename's own result : False when cancelled, a String, or a 1-based
'                   array of Strings under bMultiSelect
'-- N.B           : GetOpenFilename takes no initial folder, but honours the current directory.
'                   Application.FileDialog would take one, at the price of msoFileDialogFilePicker, which
'                   macOS lacks
'-- N.B           : ChDrive comes before ChDir, which cannot cross drives, and is skipped on a UNC path. A
'                   remembered folder that has vanished is not a failure : the dialog opens where Excel
'                   would have opened it
'----------------------------------------------------------
Public Function PickFileToOpen( _
    ByVal sFilter As String, _
    ByVal sTitle As String, _
    Optional ByVal sInitialFolder As String = vbNullString, _
    Optional ByVal bMultiSelect As Boolean = False) As Variant

    On Error GoTo ErrH:

Dim sPreviousDir    As String

    If Len(sInitialFolder) > 0 Then
        If Len(Dir$(sInitialFolder, vbDirectory)) > 0 Then
            On Error Resume Next
            sPreviousDir = CurDir$
            If Mid$(sInitialFolder, 2, 1) = ":" Then ChDrive Left$(sInitialFolder, 1)
            ChDir sInitialFolder
            If Err.Number <> 0 Then sPreviousDir = vbNullString
            Err.Clear: On Error GoTo ErrH:
        End If
    End If

    PickFileToOpen = Application.GetOpenFilename(sFilter, , sTitle, , bMultiSelect)

    '-- the current directory is process-wide state : a dialog must not leave it moved
    If Len(sPreviousDir) > 0 Then
        If Mid$(sPreviousDir, 2, 1) = ":" Then ChDrive Left$(sPreviousDir, 1)
        ChDir sPreviousDir
    End If

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "fmodFilesFunctions.PickFileToOpen", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : The folder of a full path, its trailing separator kept - the form every folder
'                   of this project takes (the library registry concatenates file names onto them)
'-- Prerequisites : sPath holds a separator
'-- Invoked       : public API
'-- Args          : sPath - a full file path
'-- Returns       : the folder, "" when the path holds no separator at all
'----------------------------------------------------------
Public Function FolderOfPath(ByVal sPath As String) As String
    FolderOfPath = Left$(sPath, InStrRev(sPath, Application.PathSeparator))
End Function

'----------------------------------------------------------
'-- Purpose       : The file name of a full path, extension included
'-- Prerequisites : none
'-- Invoked       : ufSvgImportWizard>RefreshSummary
'-- Args          : sPath - a full file path
'-- Returns       : the file name, the whole string when it holds no separator
'----------------------------------------------------------
Public Function FileOfPath(ByVal sPath As String) As String
    FileOfPath = Mid$(sPath, InStrRev(sPath, Application.PathSeparator) + 1)
End Function

'----------------------------------------------------------
'-- Purpose       : Unicode code point to character
'-- Prerequisites : none
'-- Invoked       : Me>ReadFileUtf8
'-- Args          : lCodePoint - the code point
'-- Returns       : the character
'-- N.B           : ChrW sometimes rejects values above &H7FFF, hence the wrap into a
'                   signed Integer
'----------------------------------------------------------
Private Function ChrU(ByVal lCodePoint As Long) As String
    ChrU = ChrW$(IIf(lCodePoint > &H7FFF&, lCodePoint - &H10000, lCodePoint))
End Function

'----------------------------------------------------------
'-- Purpose       : Creates a folder and every missing parent
'-- Prerequisites : none
'-- Invoked       : mxMapsLicence>InstallLicence ; mxMapsLibraries>CreateLibrary
'-- Args          : sFolder - the folder, with or without a trailing separator
'-- N.B           : MkDir creates one level and raises on a missing parent : the parents come first. An
'                   existing folder is not an error here
'-- N.B           : climbs from the folder up to the first parent that exists, never down from the root :
'                   the first segments of a network path (\\server\share) are no folders to create
'----------------------------------------------------------
Public Sub EnsureFolder(ByVal sFolder As String)

    On Error GoTo ErrH:

Dim lSeparator  As Long

    If Len(sFolder) = 0 Then Exit Sub
    If Right$(sFolder, 1) = Application.PathSeparator Then _
        sFolder = Left$(sFolder, Len(sFolder) - 1)
    If FolderExists(sFolder) Then Exit Sub

    lSeparator = InStrRev(sFolder, Application.PathSeparator)
    If lSeparator > 1 Then EnsureFolder Left$(sFolder, lSeparator - 1)
    MkDir sFolder

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, _
        "fmodFilesFunctions.EnsureFolder", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Does a folder exist ?
'-- Prerequisites : none
'-- Invoked       : Me>EnsureFolder
'-- Args          : sPath - the folder, without a trailing separator
'-- Returns       : True when it is there
'-- N.B           : the attribute mask is not optional. Dir$ leaves out hidden and system
'                   entries by default, and %APPDATA% lives under AppData, which is hidden on
'                   Windows : a bare Dir$ answers empty for it, MkDir is then called on an
'                   existing folder and raises 75.
'----------------------------------------------------------
Private Function FolderExists(ByVal sPath As String) As Boolean

    On Error Resume Next
    FolderExists = (Len(Dir$(sPath, vbDirectory Or vbHidden Or vbSystem)) > 0)
    If Err.Number <> 0 Then FolderExists = False: Err.Clear

End Function

'----------------------------------------------------------
'-- Purpose       : The OS temporary folder, as a writable long path, without a trailing
'                   separator - callers append Application.PathSeparator themselves
'-- Prerequisites : none
'-- Invoked       : public API
'-- Returns       : "C:\Users\<user>\AppData\Local\Temp" or "/var/folders/../T"
'-- N.B           : Windows : Environ("TEMP") returns the 8.3 short form when the user name is non-ASCII,
'                   which breaks a command line that quotes the path. FSO.GetFolder().Path expands it,
'                   without a Win32 Declare
'-- N.B           : Mac : Environ("TMPDIR") points inside the application sandbox container, the only
'                   place Excel may write. An empty TMPDIR raises, "/tmp" is not a valid fallback there
'-- N.B           : the value is cached in a Static : the temp folder does not change within a session
'----------------------------------------------------------
Public Function GetTempDir() As String

    On Error GoTo ErrH:

Static sCachedTempDir   As String
Dim sTemp               As String

    If Len(sCachedTempDir) > 0 Then GetTempDir = sCachedTempDir: Exit Function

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
        Err.Raise peERR_ERRHDL_CODENBR_TEMPDIRUNAVAILABLE, "fmodFilesFunctions.GetTempDir", _
            "No writable temporary folder could be resolved from the environment."

    sCachedTempDir = sTemp
    GetTempDir = sCachedTempDir

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "fmodFilesFunctions.GetTempDir", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : The folder of the user's own files, apart from the add-in : removing or replacing the
'                   add-in never touches them
'-- Prerequisites : none
'-- Invoked       : mxMapsLicence>LicenceFilePath ; mxMapsLibraries>BootstrapUserFolder
'-- Args          : none
'-- Returns       : %APPDATA%\MapeXlsm\, trailing separator included ; "" where the platform has none
'-- N.B           : the folder may not exist yet : EnsureFolder before a write
'-- N.B           : roaming on Windows : the files follow the person from one workstation to another
'----------------------------------------------------------
Public Function GetPersonalDir() As String

    On Error GoTo ErrH:

Dim sRoot   As String

    #If Mac Then
        'TODO : set a path on Mac
        sRoot = vbNullString
    #Else
        sRoot = Environ$("APPDATA")
    #End If
    If Len(sRoot) = 0 Then Exit Function

    GetPersonalDir = sRoot & Application.PathSeparator & csPERSONAL_FOLDER & Application.PathSeparator

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "fmodFilesFunctions.GetPersonalDir", Err.Description, Erl

End Function


