Attribute VB_Name = "fmodErrorsFunctions"
'******************************************************************************
' MapeXlsm project - (c) B. Chevrier
' SPDX-License-Identifier: LicenseRef-MapeXlsm-1.1
' Licensed under the MapeXlsm License 1.1
' https://mapexlsm.fr/licence
' Third-party notices : see the NOTICE file
'******************************************************************************

'------------------------------------------------------------------------------
'
' Module name   :   fmodErrorsFunctions
' Purpose       :   central error handling
'                   Dev build : propagates an error up the call chain (RaiseError, called by every ErrH handler)
'                               and shows it once at the top of the chain (DisplayError).
'                   User build : one translated sentence for the user, the detail in a log
' Depends on    :   ThisWorkbook, mxMapsLocalizer, fmodFilesFunctions
'
'------------------------------------------------------------------------------


'--------------------------------------
' Enumerations
'--------------------------------------
' Public  Enum peERR_ERRHDL_CODENBRS                                                    : error codes raised by the product itself
'--------------------------------------

'--------------------------------------
' Methods
'--------------------------------------
' Public  fmodErrors_RaiseError       (errorNo, sSrc, sProc, sDesc, lLineNo)            : re-raises the error to propagate it up the chain
' Public  fmodErrors_DisplayError     (errorNo, sSrc, sProc, sDesc, lLineNo)            : shows the error at the top of the chain ; User build : one sentence, detail logged
' Private ErrorLogPath                () As String                                      : the log file, next to the add-in ; "" when the add-in has no folder
' Private FallbackLogPath             () As String                                      : the same file in the user's own folder ; "" where the platform has none
' Private WriteErrorLog               (sPath, sDetail) As String                        : appends one entry to the log ; "" when written, else the reason
' Private UserErrorText               (sKey, sFallback, [errorNo], [sLog])              : a translated sentence, or its English fallback before translations load
'--------------------------------------

Option Explicit

Private Const msERR_ERRHDLNG_MSG_TEXT_ERRORLINENUMBER   As String = "Line number: "
Private Const msERR_ERRHDLNG_MSG_TEXT_ERRORDESCRIPTION  As String = "Error "
Private Const msERR_ERRHDLNG_MSG_TEXT_ERRORDESCRIPTION1 As String = "The following error has occured: #"
Private Const msERR_ERRHDLNG_MSG_TEXT_ERRORDESCRIPTION2 As String = "Procedure: "
Private Const msERR_ERRHDLNG_MSG_TEXT_LOGNOTWRITTEN     As String = "Log not written: "

'-- User build : the detail goes to a log next to the add-in, one generation kept past the cap
Private Const csERRORLOG_FILE                           As String = "MapeXlsm_errors.log"
Private Const clERRORLOG_MAXBYTES                       As Long = 1048576
Private Const csERR_INTERNALERROR_FALLBACK              As String = "An internal error occurred (code {1}). Its details are logged in {2}. Attach this file if you report the problem."
Private Const csERR_INTERNALERROR_TITLE_FALLBACK        As String = "MapeXlsm - internal error"


'----------------------------------------------------------
' Public enumerations
'----------------------------------------------------------

'---- Error codes raised by the product itself, gathered here from the twenty sites that used
'     bare vbObjectError + N literals. Numbers are kept where they were, except where noted :
'     nothing persists them, so renumbering is free
Public Enum peERR_ERRHDL_CODENBRS

'-- 5xx : resources and sheets
    peERR_ERRHDL_CODENBR_I18NKEYMISSING = vbObjectError + 513              'mxMapsLocalizer>LocalizeForm, >LocalizeControls
    peERR_ERRHDL_CODENBR_SHEETNOTFOUND = vbObjectError + 516               'mxMapsSheets>SetRequiredSheetByCodeName
    peERR_ERRHDL_CODENBR_SHEETTYPEUNMAPPED = vbObjectError + 517           'mxMapsSheets>IsSheetOfType
    peERR_ERRHDL_CODENBR_ADDINSAVEFAILED = vbObjectError + 518             'mxMapsSheets>SaveAddIn
    peERR_ERRHDL_CODENBR_LIBFOLDERNOTFOUND = vbObjectError + 519
    peERR_ERRHDL_CODENBR_LIBFILEEXISTS = vbObjectError + 520
    peERR_ERRHDL_CODENBR_LIBREADONLY = vbObjectError + 521
    peERR_ERRHDL_CODENBR_SOURCESHEETNOTFOUND = vbObjectError + 522
    peERR_ERRHDL_CODENBR_LIBFILENOTFOUND = vbObjectError + 523             'mxMapsLibraries>MoveSheetToLibrary
    peERR_ERRHDL_CODENBR_LIBREFERENCEDUPLICATE = vbObjectError + 524       'mxMapsLibraries>Discover
    peERR_ERRHDL_CODENBR_SHEETWRONGLIBRARY = vbObjectError + 525           'mxMapsLibraries>RequiredSheetByCodeName ; mmodCustomRibbon>RCbHideLibrary, >RCbSaveLibrary ; mxMapsGroupsListSheet>StartGroupsListModification
    peERR_ERRHDL_CODENBR_LIBPRODUCTDUPLICATE = vbObjectError + 526         'mxMapsLibraries>Discover
    peERR_ERRHDL_CODENBR_LIBROLEUNKNOWN = vbObjectError + 527              'mxMapsLibraries>LibrariesOfRole, >ExpectedFileName ; mmodCustomRibbon>RCbLibraryGetLabel
    
'-- 7xx : authoring sessions
    peERR_ERRHDL_CODENBR_MATRIXALREADYEDITED = vbObjectError + 700         'mxMapsTranslationAuthoring>CreateTranslationMatrix, >EditTranslationMatrix
    peERR_ERRHDL_CODENBR_STRINGSALREADYEDITED = vbObjectError + 701        'mxMapsLocalizer>ShowLocalizedStringsForEditing
    peERR_ERRHDL_CODENBR_MATRIXALREADYEXISTS = vbObjectError + 702         'mxMapsTranslationAuthoring>CreateTranslationMatrix
    peERR_ERRHDL_CODENBR_GROUPSLISTNOTFOUND = vbObjectError + 703          'mxMapSourceSheet>GetNewMapGroupAndMapIntersection
    peERR_ERRHDL_CODENBR_MATRIXIMPORTFAILED = vbObjectError + 704          'mxMapsTranslationAuthoring>ImportTranslationMatrixToAddIn
    peERR_ERRHDL_CODENBR_NOTUSEREDITABLE = vbObjectError + 705             'mxMapsTranslationAuthoring>EditTranslationMatrix, >CreateTranslationMatrix
    peERR_ERRHDL_CODENBR_GROUPSLISTMODEMALFORMED = vbObjectError + 706     'mxMapsGroupsListSheet>GroupsListMode ; mxMapSourceSheet>GetNewMapGroupsBySourceID
    peERR_ERRHDL_CODENBR_GROUPSMAPPINGMALFORMED = vbObjectError + 707      'mxMapsGroupsListSheet>BuildMatrixFromMapping
        
'-- 8xx : map objects, identifiers, drawing
    peERR_ERRHDL_CODENBR_DOCSHEETNOTFOUND = vbObjectError + 800            'ufUserDocumentation>DocSheet
    peERR_ERRHDL_CODENBR_DOCCHAPTERNOTFOUND = vbObjectError + 801          'ufUserDocumentation>ShowChapter
    peERR_ERRHDL_CODENBR_TEXTTYPEUNMAPPED = vbObjectError + 810            'mxMapsLocalizer>GetMapSourceTextType
    peERR_ERRHDL_CODENBR_PROJECTIONNOTIMPLEMENTED = vbObjectError + 811    'mxMapsProjections>ProjectPoint
    peERR_ERRHDL_CODENBR_PARENTEDIDUNRESOLVED = vbObjectError + 820        'mxMapSourceSheet>ResolveParentedID
    peERR_ERRHDL_CODENBR_CODESPACEMALFORMED = vbObjectError + 821          'mxMapSourceSheet>LevelCodeSpacesDictionary ; mxMapsCodeSpacesSheet>UnknownCodeSpacesOf
    peERR_ERRHDL_CODENBR_SELECTIONMATCHESNOSECTOR = vbObjectError + 822    'mxMap>DrawMap
    peERR_ERRHDL_CODENBR_SETTINGNOTSTAMPED = vbObjectError + 823           'mxMapsTaxonomyCoverage>BuildSourcesGroups, mxMapSourceSheet>SetPaddedIDLengthFromSettings
    peERR_ERRHDL_CODENBR_GEOREFERENCINGFAILED = vbObjectError + 824        'mxMapsSvgImport>ImportSvgInteractive, >ApplySvgGeoreferencing
    peERR_ERRHDL_CODENBR_REFERENCEDATAINVALID = vbObjectError + 825        'mxMapsCodeSpacesSheet>LoadReferenceSheets
    peERR_ERRHDL_CODENBR_CODESPACEENTRYUNKNOWN = vbObjectError + 826       'mxMapsCodeSpacesSheet>SpaceKey, >TypeKey ; xdevImportSVG>BuildSourceFromGeoJson
    peERR_ERRHDL_CODENBR_CODELISTINVALID = vbObjectError + 827             'mxMapsCodeListsSheet>BuildIndex, >SheetOf, >ReadSheet
    peERR_ERRHDL_CODENBR_CODELISTMISSING = vbObjectError + 828             'mxMapsCodeListsSheet>CodesOf
    peERR_ERRHDL_CODENBR_SVGIMPORTINCOMPLETE = vbObjectError + 829         'mxMapsSvgImport>ImportSvgInteractive
    peERR_ERRHDL_CODENBR_SCTRSTYPEAMBIGUOUS = vbObjectError + 830          'mxMapsCodeSpacesSheet>GetSectorsTypeForTerritory
    peERR_ERRHDL_CODENBR_NODATATODISPLAY = vbObjectError + 831             'mxMapDataSheet>AddNewDataSheet, >GetDataArrayHeaders ; mxMapsGroupsListSheet>CreateGroupsMatrixSheet
    peERR_ERRHDL_CODENBR_TYPETOKENNOTINDEXED = vbObjectError + 832         'mxMapShapes>ByLevelAndTypeTokenID
    peERR_ERRHDL_CODENBR_I18NPLACEHOLDERNOVALUE = vbObjectError + 833      'mxMapsLocalizer>GetTextWith
    peERR_ERRHDL_CODENBR_SVGPATHUNKNOWNTOKEN = vbObjectError + 834         'mxMapsSvgPaths>PathToSubPaths (mxMapShapesDrawer>DrawFreeForm adds the localized text)
    peERR_ERRHDL_CODENBR_SVGPATHEMPTY = vbObjectError + 835                'mxMapShapesDrawer>GetCoordinates
    peERR_ERRHDL_CODENBR_SVGPATHNOSTART = vbObjectError + 836              'mxMapsSvgPaths>PathToSubPaths : a segment or a closure before any move
    peERR_ERRHDL_CODENBR_SVGPATHROWMALFORMED = vbObjectError + 837         'mxMapsSvgPaths>MergeCoordRows : a row that starts with none of & m M W
    peERR_ERRHDL_CODENBR_SVGPATHNOAREA = vbObjectError + 838               'mxMapsSvgPaths>GetAnchorPoint : no sub-path with an area
    peERR_ERRHDL_CODENBR_SVGOCEANNOTUNIQUE = vbObjectError + 839           'mxMapsSvgImport>ImportSvgToMapSource : a second __OCEAN__ path
    peERR_ERRHDL_CODENBR_MAPBOUNDSUNAVAILABLE = vbObjectError + 840        'mxLegendShapes>GetMapBounds
    peERR_ERRHDL_CODENBR_NOSECTORLABEL = vbObjectError + 841               'mxDataShapeLabel
    peERR_ERRHDL_CODENBR_SERIESNOTFOUND = vbObjectError + 842              'mxDataChart>DeleteSeriesFromChart
    peERR_ERRHDL_CODENBR_LEGENDNOTFOUND = vbObjectError + 843              'mxUfCtrlEventsHFormatting2>LgndVis, >LgdOrdr
    peERR_ERRHDL_CODENBR_LICENCEREQUIRED = vbObjectError + 844             'mxMapsLicence (the regime settings)
    peERR_ERRHDL_CODENBR_CRYPTOMALFORMED = vbObjectError + 845
    peERR_ERRHDL_CODENBR_SECTORLABELTYPEMISSING = vbObjectError + 846      'mxDataShapes>DeleteSectorLabelDataShapes
    peERR_ERRHDL_CODENBR_UNKNOWNLICENCEREGIME = vbObjectError + 847        'mxMapsLicence>LabelKeyOfType
    peERR_ERRHDL_CODENBR_UNEXPECTEDACTION = vbObjectError + 848            'mxMaps>ProcessMapSources ; mxMapsGroupsListSheet>ProcessGroupsLists ;
                                                                           'mxUfCtrlEventsHDataChoice>IsDataSheetAccepted, mxBackgroundShapes>DrawBackdrop ;
                                                                           'mxMapsTranslationAuthoring>MatrixSheetName
    peERR_ERRHDL_CODENBR_SWITCHBYCODEHOLDUNBALANCED = vbObjectError + 849  'mxMaps>EndSheetSwitchByCodeHold
        
'-- 85x : flow control - not failures
    peERR_ERRHDL_CODENBR_USERCANCELLED = vbObjectError + 850               'every long-running loop
    peERR_ERRHDL_CODENBR_TEMPDIRUNAVAILABLE = vbObjectError + 860          'fmodFilesFunctions>GetTempDir
    peERR_ERRHDL_CODENBR_CODENAMENOTSET = vbObjectError + 861              'mxMapsSheets>SetSheetCodeName, >NewUserCodeName, >NewReservedCodeName

End Enum


'----------------------------------------------------------
' Methods
'----------------------------------------------------------

'----------------------------------------------------------
'-- Purpose       : Re-raises an error so it propagates up the call chain (each ErrH
'                   handler calls this). The first call of a chain (Err.Source not yet
'                   formatted) stamps the line number ; later calls append the procedure
'                   name to the propagated source.
'-- Prerequisites : none
'-- Invoked       : public API : every module's ErrH handler (RaiseError path)
'-- Args          : errorNo - the error number (Err.Number)
'                   sSrc    - the current source (Err.Source)
'                   sProc   - the "Class.Procedure" label of the raising proc
'                   sDesc   - the error description (Err.Description)
'                   lLineNo - the line number (Erl ; 0 if none)
'----------------------------------------------------------
Public Sub fmodErrors_RaiseError( _
        ByVal errorNo As Long, _
        ByVal sSrc As String, _
        ByVal sProc As String, _
        ByVal sDesc As String, _
        ByVal lLineNo As Long)

Dim sSource As String

    ' First raise of the chain = source not yet formatted by us (no injected newline).
    ' Chain position is read from the source itself, so a swallowed chain cannot leak state.
    If InStr(sSrc, vbNewLine) = 0 Then

        If lLineNo <> 0 Then
            sSource = vbNewLine & msERR_ERRHDLNG_MSG_TEXT_ERRORLINENUMBER & lLineNo & " "
        End If

        sSource = sSource & vbNewLine & sProc
    Else
        sSource = sSrc & vbNewLine & sProc
    End If

    '-- a relay with errorNo = 0 means the handler destroyed Err before calling us (any
    '   On Error statement resets it) : say so instead of raising 5 "invalid procedure call"
    If errorNo = 0 Then errorNo = vbObjectError + 1
    If errorNo = vbObjectError + 1 And Len(sDesc) = 0 Then _
        sDesc = "Error relayed with number 0 : the handler reset Err before relaying."

    Err.Raise errorNo, sSource, sDesc

End Sub

'----------------------------------------------------------
'-- Purpose       : Shows the error at the top of the call chain. The chain position is derived
'                   from Err.Source (no module state), so a swallowed chain cannot corrupt the next
'                   error's dialog.
'-- Prerequisites : none
'-- Invoked       : public API : the topmost ErrH handler (event roots / UI entry points)
'-- Args          : errorNo - the error number (Err.Number)
'                   sSrc    - the current source (Err.Source)
'                   sProc   - the "Class.Procedure" label of the raising proc
'                   sDesc   - the error description (Err.Description)
'                   lLineNo - the line number (Erl ; 0 if none)
'-- N.B           : the dev build shows the whole detail. The User build appends it to a log and
'                   shows one translated sentence with a short code and the log path ; an error
'                   whose description is a sentence written for the user is shown as it is
'-- N.B           : a log that cannot be written never hides an error : the entry goes to the user's own
'                   folder, with the reason ; when that fails too, the detail and both reasons are shown
'----------------------------------------------------------
Public Sub fmodErrors_DisplayError( _
        ByVal errorNo As Long, _
        ByVal sSrc As String, _
        ByVal sProc As String, _
        ByVal sDesc As String, _
        ByVal lLineNo As Long)

Dim sDetail     As String
Dim sLogPath    As String
Dim sLogFailure As String
Dim sCode       As String

    ' A user cancellation is not an error : the rollback already ran, say so plainly
    If errorNo = peERR_ERRHDL_CODENBR_USERCANCELLED Then
        MsgBox sDesc, vbInformation
        Exit Sub
    End If

    ' Error occurred directly in the top proc = source not formatted by any RaiseError below.
    If InStr(sSrc, vbNewLine) = 0 Then
        ' Reset string to remove "VBAProject" and add line number if it exists
        sSrc = IIf(lLineNo = 0, vbNullString, vbNewLine & msERR_ERRHDLNG_MSG_TEXT_ERRORLINENUMBER & lLineNo)
    End If

    sDetail = msERR_ERRHDLNG_MSG_TEXT_ERRORDESCRIPTION1 & errorNo & vbNewLine _
            & " " & sDesc & vbNewLine & vbNewLine _
            & msERR_ERRHDLNG_MSG_TEXT_ERRORDESCRIPTION2 & sSrc & vbNewLine & sProc

'---- dev build : the whole detail
    If ThisWorkbook.IsDevBuild Then
        MsgBox sDetail, , msERR_ERRHDLNG_MSG_TEXT_ERRORDESCRIPTION
        Exit Sub
    End If

'---- User build : the detail goes to the log first
    sLogPath = ErrorLogPath()
    sLogFailure = WriteErrorLog(sLogPath, sDetail)

'---- not written there : the user's own folder, and the entry says why
    If Len(sLogFailure) > 0 Then
        sDetail = sDetail & vbNewLine & vbNewLine & msERR_ERRHDLNG_MSG_TEXT_LOGNOTWRITTEN & sLogPath & " : " & sLogFailure
        sLogPath = FallbackLogPath()
        sLogFailure = WriteErrorLog(sLogPath, sDetail)
    End If

'---- written nowhere : the detail and both reasons are shown
    If Len(sLogFailure) > 0 Then
        sDetail = sDetail & vbNewLine & msERR_ERRHDLNG_MSG_TEXT_LOGNOTWRITTEN & sLogPath & " : " & sLogFailure
        MsgBox sDetail, vbExclamation, msERR_ERRHDLNG_MSG_TEXT_ERRORDESCRIPTION
        Exit Sub
    End If

    Select Case errorNo
        '-- descriptions that are translated sentences, written for the user
        Case peERR_ERRHDL_CODENBR_SOURCESHEETNOTFOUND, peERR_ERRHDL_CODENBR_SVGPATHUNKNOWNTOKEN
            MsgBox sDesc, vbExclamation, _
                   UserErrorText("MBX_USRWARNG_MSG_TITL_INTERNALERROR", csERR_INTERNALERROR_TITLE_FALLBACK)

        Case Else
            '-- a product error reads MX<n>, an Excel or VBA one keeps its own number
            sCode = IIf(errorNo < 0, "MX" & (errorNo - vbObjectError), CStr(errorNo))
            MsgBox UserErrorText("MBX_USRWARNG_MSG_TEXT_INTERNALERROR", csERR_INTERNALERROR_FALLBACK, sCode, sLogPath), _
                   vbExclamation, _
                   UserErrorText("MBX_USRWARNG_MSG_TITL_INTERNALERROR", csERR_INTERNALERROR_TITLE_FALLBACK)
    End Select

End Sub

'----------------------------------------------------------
'-- Purpose       : The error log, next to the add-in
'-- Prerequisites : none
'-- Invoked       : Me>fmodErrors_DisplayError
'-- Returns       : the full path ; "" when the add-in has no folder
'----------------------------------------------------------
Private Function ErrorLogPath() As String

    If Len(ThisWorkbook.Path) = 0 Then Exit Function
    ErrorLogPath = ThisWorkbook.Path & Application.PathSeparator & csERRORLOG_FILE

End Function

'----------------------------------------------------------
'-- Purpose       : The second place for the error log : the user's own folder, created when missing
'-- Prerequisites : none
'-- Invoked       : Me>fmodErrors_DisplayError
'-- Args          : none
'-- Returns       : the full path ; "" where the platform has no such folder
'-- N.B           : swallows its own failure on purpose : a folder that cannot be created makes the write
'                   fail, and Me>WriteErrorLog answers why
'----------------------------------------------------------
Private Function FallbackLogPath() As String

Dim sDir As String

    On Error Resume Next
    sDir = GetPersonalDir()
    EnsureFolder sDir
    On Error GoTo 0

    If Len(sDir) > 0 Then FallbackLogPath = sDir & csERRORLOG_FILE

End Function

'----------------------------------------------------------
'-- Purpose       : Appends one entry to the error log : time, versions, then the detail
'-- Prerequisites : none
'-- Invoked       : Me>fmodErrors_DisplayError
'-- Args          : sPath   - the log file
'                   sDetail - the error detail, as the dev build shows it
'-- Returns       : "" when the entry is written ; the reason otherwise
'-- N.B           : past clERRORLOG_MAXBYTES the file becomes ".old" (one generation kept) and the
'                   log starts again
'-- N.B           : answers its own failure instead of raising it : the log is a second channel, and the
'                   caller shows the full detail when no log can be written - nothing is lost
'----------------------------------------------------------
Private Function WriteErrorLog(ByVal sPath As String, ByVal sDetail As String) As String

Dim iFile As Integer

    On Error GoTo LogFailed:

    If Len(sPath) = 0 Then
        WriteErrorLog = "no folder"
        Exit Function
    End If

    If Len(Dir$(sPath)) > 0 Then
        If FileLen(sPath) > clERRORLOG_MAXBYTES Then
            If Len(Dir$(sPath & ".old")) > 0 Then Kill sPath & ".old"
            Name sPath As sPath & ".old"
        End If
    End If

    iFile = FreeFile
    Open sPath For Append As #iFile
    Print #iFile, String$(80, "-")
    Print #iFile, Format$(Now, "yyyy-mm-dd hh:nn:ss") & _
                  "  MapeXlsm " & ThisWorkbook.MapeXlsmVersion() & _
                  "  Excel " & Application.Version & _
                  "  " & Application.OperatingSystem
    Print #iFile, sDetail
    Close #iFile

    Exit Function

LogFailed:
    WriteErrorLog = "#" & Err.Number & " " & Err.Description & " (" & Erl & ")"
    On Error Resume Next
    If iFile <> 0 Then Close #iFile

End Function

'----------------------------------------------------------
'-- Purpose       : A translated sentence for the error dialog, its placeholders {1} and {2}
'                   filled ; the English fallback when the translations are not loaded yet
'-- Prerequisites : none
'-- Invoked       : Me>fmodErrors_DisplayError
'-- Args          : sKey      - the i18n key
'                   sFallback - the English text, with the same placeholders
'                   sValue1   - optional, fills {1}
'                   sValue2   - optional, fills {2}
'-- Returns       : the sentence
'-- N.B           : an error can reach the dialog before mxMaps exists (at startup) : reading the
'                   localizer is guarded, and its failure falls back to the English constant -
'                   showing an error must never raise one
'----------------------------------------------------------
Private Function UserErrorText( _
        ByVal sKey As String, _
        ByVal sFallback As String, _
        Optional ByVal sValue1 As String = vbNullString, _
        Optional ByVal sValue2 As String = vbNullString) As String

Dim sText As String

    On Error Resume Next
    sText = ThisWorkbook.Maps.MapsLocalizer.GetText(sKey)
    On Error GoTo 0

    If Len(sText) = 0 Or sText = sKey Then sText = sFallback
    sText = Replace(sText, "{1}", sValue1)
    sText = Replace(sText, "{2}", sValue2)

    UserErrorText = sText

End Function


