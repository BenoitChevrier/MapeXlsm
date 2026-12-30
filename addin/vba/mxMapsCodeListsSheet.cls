VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "mxMapsCodeListsSheet"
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
' Class name    : mxMapsCodeListsSheet
' Hierarchy     : ThisWorkbook > mxMaps > mxMapsCodeListsSheet
' Purpose       : Owns the code lists : for a code space, the codes that exist, with their label,
'                 their parent code, their validity, and their name in every language.
'                 A code is current (no end date), retired (it existed and has an end date)
'                 or UNKNOWN (it never existed in the space)
' Depends on    : mxMaps, mxMapsLibraries, mxMapsSheets, mxMapsCodeSpacesSheet, gpcDictionary, fmodRangesFunctions
'
' N.B:
' One sheet     : per issuer, not per code space : an office publishes its nomenclatures together, at
'   per issuer    one edition, under one licence : Insee (the French statistics institute) its regions,
'                 departments and municipalities, Eurostat its four NUTS levels (the EU's statistical
'                 regions). A sheet therefore holds several spaces, each row naming its own.
' The names     : the translation of a code lives here, in a column per language, and not in
'                 the matrix of each map source : what names a territory is translated once for
'                 every source coded in that space. One name per code per language : a short
'                 label is a display choice of one map, not a property of a territory, and stays an
'                 optional override in that map's own matrix
' Loading       : Indexed and on demand. The index is built by reading one cell per sheet - the
'                 spaces it declares - so asking whether a space has a list opens nothing. A sheet
'                 is read whole, once, the first time one of its spaces is questioned.
'
'------------------------------------------------------------------------------


'--------------------------------------
' Enumerations
'--------------------------------------
' Public  Enum peFCT_CDLIST_CODESTATUS                                                  : what a code is in its space
' Public  Enum peFCT_CDLIST_DETECTION_COLS                                              : the columns of a detection ranking
' Private Enum ceRNG_CDLIST_COL                                                         : code-list sheet columns
' Private Enum ceRNG_CDLIST_ROW                                                         : code-list sheet rows
'--------------------------------------

'--------------------------------------
' Methods
'--------------------------------------
' Public  HasCodeList                   (ByVal sCodeSpace As String) As Boolean         : True if a code list covers the space - reads the index only
' Public  CodeStatus                    (ByVal sCodeSpace As String, _
'                                        ByVal sCode As String) _
'                                                          As peFCT_CDLIST_CODESTATUS   : current, retired or unknown ; raises without a list
' Public  GetCodeLabel                  (ByVal sCodeSpace As String, _
'                                        ByVal sCode As String) As String               : the issuer's label ; "" when unavailable
' Public  GetLocalizedCodeLabel         (ByVal sCodeSpace As String, _
'                                        ByVal sCode As String, _
'                                        ByVal sLang As String) As String               : its name in one language ; "" = miss, the caller falls back
' Public  GetParentCode                 (ByVal sCodeSpace As String, _
'                                        ByVal sCode As String) As String               : the parent code ; "" when unavailable
' Public  GetCodeValidTo                (ByVal sCodeSpace As String, _
'                                        ByVal sCode As String) As String               : the end date ; "" when current or unavailable
' Public  GetCodeListLanguages          (ByVal sCodeSpace As String) As Variant         : the LCIDs its sheet heads its columns with
' Public  DetectCodeSpaces              (ByVal cCodes As Collection) As Variant         : the spaces whose list holds the codes, best first
' Public  ClearCache                    ()                                              : drops the index and the lists (after editing a sheet)
' Private BuildIndex                    ()                                              : reads which spaces each sheet declares - one cell per sheet
' Private EnsureLoaded                  (ByVal sCodeSpace As String) As Boolean         : reads the sheet holding a space, once ; False when unindexed
' Private SheetOf                       (ByVal sCodeSpace As String) As Worksheet       : the sheet an indexed space lives in ; raises when it is gone
' Private ReadSheet                     (ByRef oSheet As Worksheet)                     : reads and validates one sheet, all its spaces at once
' Private CodesOf                       (ByVal sCodeSpace As String) As gpcDictionary   : the codes of a space ; raises without a list
' Private CodeRow                       (ByVal sCodeSpace As String, _
'                                        ByVal sCode As String) As Variant              : the row of a code ; Empty when unavailable
' Private IsIsoDateOrEmpty              (ByVal sDate As String) As Boolean              : True for "" or "YYYY-MM-DD"
' Private RaiseInvalid                  (ByVal oSheet As Worksheet, _
'                                        ByVal sWhat As String)                         : raises the code-list data fault
'--------------------------------------

Option Explicit

'----- Class instance
Private cdctIndex                       As gpcDictionary    'code space -> Array(library UID, sheet codename) : the cheap index
Private cdctLists                       As gpcDictionary    'code space -> gpcDictionary (code -> row array, absolute column indexes)
Private cdctCurrentCounts               As gpcDictionary    'code space -> number of its current codes
Private cdctLangCols                    As gpcDictionary    'code space -> gpcDictionary (language -> its column index in the row array)
Private cdctReadSheets                  As gpcDictionary    'sheet codename -> True : a sheet is read once, whole

'----- Public enumerations
Public Enum peFCT_CDLIST_CODESTATUS
    peFCT_CDLIST_CODESTATUS_UNKNOWN = 0     'never existed in the space
    peFCT_CDLIST_CODESTATUS_CURRENT = 1     'exists, no end date
    peFCT_CDLIST_CODESTATUS_RETIRED = 2     'existed, has an end date
End Enum

Public Enum peFCT_CDLIST_DETECTION_COLS
    peFCT_CDLIST_DETECTION_COL_SPACE = 1    'the code space
    peFCT_CDLIST_DETECTION_COL_COVERAGE = 2 'codes found in the list / distinct codes given, 0 to 1
    peFCT_CDLIST_DETECTION_COL_SHARE = 3    'current codes found / current codes of the list, 0 to 1
    peFCT_CDLIST_DETECTION_COL_MATCHED = 4  'codes found in the list, current or retired
    peFCT_CDLIST_DETECTION_COL_CURRENT = 5  'of which current
    peFCT_CDLIST_DETECTION_COL_RETIRED = 6  'of which retired
End Enum

'----- Class enumerations
'-- Columns of a code-list sheet : a metadata block (A:B), then the table (D:...), as in a groups list.
'   After the validity columns come the languages, one column per LCID, read by header and in any order
Private Enum ceRNG_CDLIST_COL
    ceRNG_CDLIST_COL_META_LABEL = 1         'col A : metadata labels - decorative, never read
    ceRNG_CDLIST_COL_META = 2               'col B : metadata values
    ceRNG_CDLIST_COL_CODESPACE = 4          'col D : the space this row belongs to, one of those the sheet declares
    ceRNG_CDLIST_COL_CODE = 5               'col E : the code, as the issuer writes it
    ceRNG_CDLIST_COL_LABEL = 6              'col F : its label, as the issuer writes it
    ceRNG_CDLIST_COL_PARENT = 7             'col G : its parent code, in the parent space the dictionary declares
    ceRNG_CDLIST_COL_VALIDFROM = 8          'col H : first day of validity, "YYYY-MM-DD" ; empty = not known
    ceRNG_CDLIST_COL_VALIDTO = 9            'col I : the date it ceased, "YYYY-MM-DD" ; empty = current
    ceRNG_CDLIST_COL_FIRSTLANG = 10         'col J : first language column ; its header is an LCID
End Enum

Private Enum ceRNG_CDLIST_ROW
    ceRNG_CDLIST_ROW_HEADER = 1             'table header row : the language headers are read there
    ceRNG_CDLIST_ROW_FIRSTDATA = 2          'first code row
    ceRNG_CDLIST_ROW_META_ISSUER = 2        'col B : the issuer, mandatory - the sheet's identity
    ceRNG_CDLIST_ROW_META_SOURCE = 3        'col B : where the codes come from - informative
    ceRNG_CDLIST_ROW_META_LICENCE = 4       'col B : the licence of that source - informative
    ceRNG_CDLIST_ROW_META_EDITION = 5       'col B : the edition date of that source - informative
    ceRNG_CDLIST_ROW_META_CODESPACES = 6    'col B : the spaces this sheet holds, "|" separated, mandatory - the index
End Enum


'----------------------------------------------------------
' Methods
'----------------------------------------------------------

'----------------------------------------------------------
'-- Purpose       : True if a code-list sheet covers the space
'-- Prerequisites : none - builds the index if needed, and opens no sheet to answer
'-- Invoked       : mxMapSourceSheet>ControlNewMapSourceSheet ; mxMapsGroupsListSheet>CheckGroupsRows
'-- Args          : sCodeSpace - the space token, compared upper case
'----------------------------------------------------------
Public Function HasCodeList(ByVal sCodeSpace As String) As Boolean

    On Error GoTo ErrH:

    If cdctIndex Is Nothing Then BuildIndex
    HasCodeList = cdctIndex.Exists(UCase$(Trim$(sCodeSpace)))

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsCodeListsSheet.HasCodeList", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : What a code is in its space : current, retired, or unknown
'-- Prerequisites : the space has a list : a space without one raises (HasCodeList first) - "no list"
'                   must never read as "unknown code", which the controls refuse
'-- Invoked       : mxMapSourceSheet>ControlNewMapSourceSheet ; mxMapsGroupsListSheet>AppendCodeListVerdict
'-- Args          : sCodeSpace - the space token
'                   sCode      - the code, compared as written (trimmed)
'----------------------------------------------------------
Public Function CodeStatus(ByVal sCodeSpace As String, ByVal sCode As String) As peFCT_CDLIST_CODESTATUS

    On Error GoTo ErrH:

Dim dctCodes    As gpcDictionary
Dim avRow()     As Variant

    Set dctCodes = CodesOf(sCodeSpace)
    sCode = Trim$(sCode)
    If Not dctCodes.Exists(sCode) Then
        CodeStatus = peFCT_CDLIST_CODESTATUS_UNKNOWN
        Exit Function
    End If

    avRow = dctCodes.Item(sCode)
    If Len(avRow(ceRNG_CDLIST_COL_VALIDTO)) = 0 Then
        CodeStatus = peFCT_CDLIST_CODESTATUS_CURRENT
    Else
        CodeStatus = peFCT_CDLIST_CODESTATUS_RETIRED
    End If

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsCodeListsSheet.CodeStatus", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : The label of a code, as its issuer writes it
'-- Prerequisites : none (tolerant : "" when the space has no list or the code is unknown)
'-- Invoked       : xdevProjectObjectsTests>xdevProbeCodeLists
'----------------------------------------------------------
Public Function GetCodeLabel(ByVal sCodeSpace As String, ByVal sCode As String) As String

    On Error GoTo ErrH:

Dim vRow As Variant

    vRow = CodeRow(sCodeSpace, sCode)
    If IsArray(vRow) Then GetCodeLabel = CStr(vRow(ceRNG_CDLIST_COL_LABEL))

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsCodeListsSheet.GetCodeLabel", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : The name of a code in one language : the translation a territory carries, shared
'                   by every map source whose level is coded in that space
'-- Prerequisites : none (tolerant)
'-- Invoked       : mxMapSourceSheet>GetSectorLabel
'-- Args          : sCodeSpace - the space token, compared upper case ; "" answers ""
'                   sCode      - the code, as the issuer writes it
'                   sLang      - target language
'-- Returns       : the name, or "" when the space has no list, the code has no row, the sheet has no
'                   column for that language, or that cell is empty - an empty answer is the caller's
'                   cue to fall back, and that is the whole contract
'-- N.B           : one name per code per language. A short label is a display choice of one map, not
'                   a property of a territory : it stays an optional override in that map's matrix
'----------------------------------------------------------
Public Function GetLocalizedCodeLabel( _
    ByVal sCodeSpace As String, _
    ByVal sCode As String, _
    ByVal sLang As String) As String

    On Error GoTo ErrH:

Dim dctCols As gpcDictionary
Dim vRow    As Variant
Dim sSpace  As String, sKey As String

    sSpace = UCase$(Trim$(sCodeSpace))
    sKey = Trim$(sLang)
    If Len(sSpace) = 0 Or Len(Trim$(sCode)) = 0 Or Len(sKey) = 0 Then Exit Function

    vRow = CodeRow(sSpace, sCode)
    If Not IsArray(vRow) Then Exit Function

    If Not cdctLangCols.Exists(sSpace) Then Exit Function
    Set dctCols = cdctLangCols.Item(sSpace)
    If Not dctCols.Exists(sKey) Then Exit Function

    GetLocalizedCodeLabel = CStr(vRow(dctCols.Item(sKey)))

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsCodeListsSheet.GetLocalizedCodeLabel", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : The parent code of a code, in the parent space the dictionary declares
'-- Prerequisites : none (tolerant : "" when the space has no list, the code is unknown or has no parent)
'-- Invoked       : xdevProjectObjectsTests>xdevProbeCodeLists
'----------------------------------------------------------
Public Function GetParentCode(ByVal sCodeSpace As String, ByVal sCode As String) As String

    On Error GoTo ErrH:

Dim vRow As Variant

    vRow = CodeRow(sCodeSpace, sCode)
    If IsArray(vRow) Then GetParentCode = CStr(vRow(ceRNG_CDLIST_COL_PARENT))

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsCodeListsSheet.GetParentCode", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : The date a retired code ceased
'-- Prerequisites : none (tolerant : "" when current, unknown, or the space has no list)
'-- Invoked       : mxMapSourceSheet>ControlNewMapSourceSheet ; mxMapsGroupsListSheet>AppendCodeListVerdict ;
'----------------------------------------------------------
Public Function GetCodeValidTo(ByVal sCodeSpace As String, ByVal sCode As String) As String

    On Error GoTo ErrH:

Dim vRow As Variant

    vRow = CodeRow(sCodeSpace, sCode)
    If IsArray(vRow) Then GetCodeValidTo = CStr(vRow(ceRNG_CDLIST_COL_VALIDTO))

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsCodeListsSheet.GetCodeValidTo", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : The languages a code list carries : the LCIDs its sheet heads its columns with
'-- Prerequisites : none - builds the index if needed
'-- Invoked       : mxMapsLocalizer>GetMapAvailableLanguages
'-- Args          : sCodeSpace - the space token, compared upper case
'-- Returns       : a 0-based array of language codes ; Empty when no list covers the space
'-- N.B           : when the sheet is not loaded yet, only its header row is read : asking for the
'                   languages of a space must not cost the tens of thousands of rows of a list of French
'                   municipalities
'-- N.B           : tolerant where ReadSheet is loud : a header that is not an LCID is skipped
'                   here and raises there. Reading a list is a contract, peeking at one is not
'----------------------------------------------------------
Public Function GetCodeListLanguages(ByVal sCodeSpace As String) As Variant

    On Error GoTo ErrH:

Dim dctCols As gpcDictionary
Dim oSheet  As Worksheet
Dim asOut() As String
Dim sSpace  As String, sHeader As String
Dim lLastCol As Long
Dim i        As Long, j As Long

    If cdctIndex Is Nothing Then BuildIndex
    sSpace = UCase$(Trim$(sCodeSpace))
    If Not cdctIndex.Exists(sSpace) Then Exit Function

    If cdctLangCols.Exists(sSpace) Then
        Set dctCols = cdctLangCols.Item(sSpace)
    Else
        Set oSheet = SheetOf(sSpace)
        Set dctCols = New gpcDictionary
        lLastCol = oSheet.Cells(ceRNG_CDLIST_ROW_HEADER, oSheet.Columns.Count).End(xlToLeft).Column
        For j = ceRNG_CDLIST_COL_FIRSTLANG To lLastCol
            sHeader = Trim$(CStr(oSheet.Cells(ceRNG_CDLIST_ROW_HEADER, j).Value2 & vbNullString))
            If IsNumeric(sHeader) Then
                If Not dctCols.Exists(sHeader) Then dctCols.Add sHeader, j
            End If
        Next j
    End If
    If dctCols.Count = 0 Then Exit Function

    ReDim asOut(0 To dctCols.Count - 1)
    For i = 0 To dctCols.Count - 1
        asOut(i) = CStr(dctCols.Keys(i))
    Next i
    GetCodeListLanguages = asOut

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsCodeListsSheet.GetCodeListLanguages", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Ranks the code spaces whose list holds a set of codes : what a source level most likely declares
'-- Prerequisites : none - builds the index if needed
'-- Invoked       : ufSourceCodeSpaces>FillLevel
'-- Args          : cCodes - the codes of one level ; duplicates allowed (a multi-part sector repeats)
'-- Returns       : 2D array (1 To n, peFCT_CDLIST_DETECTION_COLS), best candidate first ; Empty when no
'                   list holds any of the codes. Ranked on coverage, then on share
'-- N.B           : the code lengths of the registry pre-filter the candidates, and they are read without
'                   opening a single list : a space no given code can belong to is never loaded
'----------------------------------------------------------
Public Function DetectCodeSpaces(ByVal cCodes As Collection) As Variant

    On Error GoTo ErrH:

Dim dctDistinct As gpcDictionary
Dim dctCodes    As gpcDictionary
Dim avRows()    As Variant
Dim avOut()     As Variant
Dim avRow       As Variant, vSwap As Variant
Dim vSpace      As Variant, vCode As Variant
Dim sCode       As String
Dim bCandidate  As Boolean
Dim lCurrent    As Long, lRetired As Long, lMin As Long, lMax As Long
Dim n           As Long, i As Long, j As Long, k As Long

    If cdctIndex Is Nothing Then BuildIndex

    Set dctDistinct = New gpcDictionary
    For Each vCode In cCodes
        sCode = Trim$(CStr(vCode))
        If Len(sCode) > 0 Then
            If Not dctDistinct.Exists(sCode) Then dctDistinct.Add sCode, vbNullString
        End If
    Next vCode
    If dctDistinct.Count = 0 Or cdctIndex.Count = 0 Then Exit Function

'---- one row per list holding at least one of the codes
    ReDim avRows(1 To cdctIndex.Count, peFCT_CDLIST_DETECTION_COL_SPACE To peFCT_CDLIST_DETECTION_COL_RETIRED)
    For Each vSpace In cdctIndex.Keys
        lMin = ThisWorkbook.Maps.MapsCodeSpacesSheet.GetCodeLengthMin(CStr(vSpace))
        lMax = ThisWorkbook.Maps.MapsCodeSpacesSheet.GetCodeLengthMax(CStr(vSpace))

        '-- the lengths decide whether this space is worth opening at all
        bCandidate = False
        For Each vCode In dctDistinct.Keys
            If Len(CStr(vCode)) >= lMin And Len(CStr(vCode)) <= lMax Then
                bCandidate = True
                Exit For
            End If
        Next vCode
        If bCandidate Then
            If Not EnsureLoaded(CStr(vSpace)) Then bCandidate = False
        End If

        If bCandidate Then
            Set dctCodes = cdctLists.Item(CStr(vSpace))
            lCurrent = 0
            lRetired = 0
            For Each vCode In dctDistinct.Keys
                sCode = CStr(vCode)
                If Len(sCode) >= lMin And Len(sCode) <= lMax Then
                    If dctCodes.Exists(sCode) Then
                        avRow = dctCodes.Item(sCode)
                        If Len(avRow(ceRNG_CDLIST_COL_VALIDTO)) = 0 Then lCurrent = lCurrent + 1 Else lRetired = lRetired + 1
                    End If
                End If
            Next vCode
            If lCurrent + lRetired > 0 Then
                n = n + 1
                avRows(n, peFCT_CDLIST_DETECTION_COL_SPACE) = CStr(vSpace)
                avRows(n, peFCT_CDLIST_DETECTION_COL_COVERAGE) = (lCurrent + lRetired) / dctDistinct.Count
                If cdctCurrentCounts.Item(CStr(vSpace)) > 0 Then
                    avRows(n, peFCT_CDLIST_DETECTION_COL_SHARE) = lCurrent / cdctCurrentCounts.Item(CStr(vSpace))
                Else
                    avRows(n, peFCT_CDLIST_DETECTION_COL_SHARE) = 0#
                End If
                avRows(n, peFCT_CDLIST_DETECTION_COL_MATCHED) = lCurrent + lRetired
                avRows(n, peFCT_CDLIST_DETECTION_COL_CURRENT) = lCurrent
                avRows(n, peFCT_CDLIST_DETECTION_COL_RETIRED) = lRetired
            End If
        End If
    Next vSpace
    If n = 0 Then Exit Function

'---- insertion sort, coverage then share, both descending : a handful of rows at most
    For i = 2 To n
        j = i
        Do While j > 1
            If avRows(j - 1, peFCT_CDLIST_DETECTION_COL_COVERAGE) > avRows(j, peFCT_CDLIST_DETECTION_COL_COVERAGE) Then Exit Do
            If avRows(j - 1, peFCT_CDLIST_DETECTION_COL_COVERAGE) = avRows(j, peFCT_CDLIST_DETECTION_COL_COVERAGE) _
               And avRows(j - 1, peFCT_CDLIST_DETECTION_COL_SHARE) >= avRows(j, peFCT_CDLIST_DETECTION_COL_SHARE) Then Exit Do
            For k = peFCT_CDLIST_DETECTION_COL_SPACE To peFCT_CDLIST_DETECTION_COL_RETIRED
                vSwap = avRows(j - 1, k)
                avRows(j - 1, k) = avRows(j, k)
                avRows(j, k) = vSwap
            Next k
            j = j - 1
        Loop
    Next i

    ReDim avOut(1 To n, peFCT_CDLIST_DETECTION_COL_SPACE To peFCT_CDLIST_DETECTION_COL_RETIRED)
    For i = 1 To n
        For k = peFCT_CDLIST_DETECTION_COL_SPACE To peFCT_CDLIST_DETECTION_COL_RETIRED
            avOut(i, k) = avRows(i, k)
        Next k
    Next i
    DetectCodeSpaces = avOut

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsCodeListsSheet.DetectCodeSpaces", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Drops the index and everything read - use after editing a code-list sheet
'-- Invoked       : Me>BuildIndex ; xdevProjectObjectsTests>xdevProbeCodeLists
'----------------------------------------------------------
Public Sub ClearCache()
    Set cdctIndex = Nothing
    Set cdctLists = Nothing
    Set cdctCurrentCounts = Nothing
    Set cdctLangCols = Nothing
    Set cdctReadSheets = Nothing
End Sub

'----------------------------------------------------------
'-- Purpose       : Reads which code spaces each sheet declares, and nothing else : the index that
'                   lets a space be found without opening the list that holds it
'-- Prerequisites : the reference data loads
'-- Invoked       : Me>DetectCodeSpaces, >EnsureLoaded, >HasCodeList
'-- N.B           : One cell per sheet (col B, row ceRNG_CDLIST_ROW_META_CODESPACES). The declaration is
'                   a contract : ReadSheet refuses a sheet whose rows name a space it did not declare,
'                   or that declares a space it holds no row for
'-- N.B           : the lists are product data : a fault raises, nothing is skipped
'----------------------------------------------------------
Private Sub BuildIndex()

    On Error GoTo ErrH:

Dim oSheet      As Worksheet
Dim oLibrary    As mxMapsLibrary
Dim avSpaces    As Variant
Dim sIssuer     As String, sSpace As String
Dim i           As Long

    ClearCache
    Set cdctIndex = New gpcDictionary
    Set cdctLists = New gpcDictionary
    Set cdctCurrentCounts = New gpcDictionary
    Set cdctLangCols = New gpcDictionary
    Set cdctReadSheets = New gpcDictionary

    For Each oSheet In ThisWorkbook.Maps.MapsLibraries.SheetsOfTypeAcrossLibraries(peOBJ_MTYPES_SHTTYPE_CODELIST)

        sIssuer = Trim$(CStr(oSheet.Cells(ceRNG_CDLIST_ROW_META_ISSUER, ceRNG_CDLIST_COL_META).Value2 & vbNullString))
        If Len(sIssuer) = 0 Then RaiseInvalid oSheet, "names no issuer"

        avSpaces = Split(UCase$(Trim$(CStr( _
            oSheet.Cells(ceRNG_CDLIST_ROW_META_CODESPACES, ceRNG_CDLIST_COL_META).Value2 & vbNullString))), _
            ThisWorkbook.PROJECTFIELDSPLITTER)
        If UBound(avSpaces) < 0 Then RaiseInvalid oSheet, "declares no code space"

        Set oLibrary = ThisWorkbook.Maps.MapsLibraries.LibraryOfSheet(oSheet)
        If oLibrary Is Nothing Then RaiseInvalid oSheet, "sits outside any library"

        For i = LBound(avSpaces) To UBound(avSpaces)
            sSpace = Trim$(avSpaces(i))
            If Len(sSpace) = 0 Then RaiseInvalid oSheet, "declares an empty code space"
            If Not ThisWorkbook.Maps.MapsCodeSpacesSheet.CodeSpaceExists(sSpace) Then _
                RaiseInvalid oSheet, "declares '" & sSpace & "', which the reference data does not know"
            If cdctIndex.Exists(sSpace) Then _
                RaiseInvalid oSheet, "declares '" & sSpace & "', which another code-list sheet already declares"
            cdctIndex.Add sSpace, Array(oLibrary.UID, oSheet.CodeName)
        Next i
    Next oSheet

    Exit Sub

ErrH:
    Dim lErrN As Long, sErrSrc As String, sErrDesc As String, lErrLine As Long
    lErrN = Err.Number: sErrSrc = Err.Source: sErrDesc = Err.Description: lErrLine = Erl
    ClearCache
    fmodErrors_RaiseError lErrN, sErrSrc, "mxMapsCodeListsSheet.BuildIndex", sErrDesc, lErrLine

End Sub

'----------------------------------------------------------
'-- Purpose       : Makes sure the codes of a space are in the cache, reading its sheet whole once
'-- Prerequisites : none - builds the index if needed
'-- Invoked       : Me>CodeRow, >CodesOf, >DetectCodeSpaces
'-- Args          : sCodeSpace - the space token, already upper case and trimmed
'-- Returns       : True when the space has a list and it is loaded ; False when no sheet declares it
'-- N.B           : the identity kept by the index is the library UID, never the workbook object : a
'                   library that closes and reopens must not leave a dead reference behind. A space the
'                   index knows whose library or sheet has gone raises - the index is a contract
'----------------------------------------------------------
Private Function EnsureLoaded(ByVal sCodeSpace As String) As Boolean

    On Error GoTo ErrH:

Dim oSheet   As Worksheet

    If cdctIndex Is Nothing Then BuildIndex
    If Not cdctIndex.Exists(sCodeSpace) Then Exit Function
    If cdctLists.Exists(sCodeSpace) Then
        EnsureLoaded = True
        Exit Function
    End If

    Set oSheet = SheetOf(sCodeSpace)
    If Not cdctReadSheets.Exists(oSheet.CodeName) Then ReadSheet oSheet
    EnsureLoaded = cdctLists.Exists(sCodeSpace)

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsCodeListsSheet.EnsureLoaded", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : The sheet an indexed code space lives in
'-- Prerequisites : the index is built and knows the space
'-- Invoked       : Me>EnsureLoaded, >GetCodeListLanguages
'-- Args          : sCodeSpace - the space token, already upper case and trimmed
'-- Returns       : the worksheet ; raises when its library or its sheet is gone
'-- N.B           : the identity kept by the index is the library UID, never the workbook object :
'                   a library that closes and reopens must not leave a dead reference behind
'----------------------------------------------------------
Private Function SheetOf(ByVal sCodeSpace As String) As Worksheet

    On Error GoTo ErrH:

Dim oLibrary As mxMapsLibrary
Dim vEntry   As Variant

    vEntry = cdctIndex.Item(sCodeSpace)
    Set oLibrary = ThisWorkbook.Maps.MapsLibraries.LibraryByUID(CStr(vEntry(0)))
    
    If oLibrary Is Nothing Then _
        Err.Raise peERR_ERRHDL_CODENBR_CODELISTINVALID, "mxMapsCodeListsSheet.SheetOf", _
            "The library holding the code list of '" & sCodeSpace & "' is no longer known."
    Set SheetOf = ThisWorkbook.Maps.MapsSheets.SetSheetByCodeName(oLibrary.Workbook, CStr(vEntry(1)))
    
    If SheetOf Is Nothing Then _
        Err.Raise peERR_ERRHDL_CODENBR_CODELISTINVALID, "mxMapsCodeListsSheet.SheetOf", _
            "Sheet '" & CStr(vEntry(1)) & "', the code list of '" & sCodeSpace & "', is gone from " & _
            oLibrary.FileName & "."

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsCodeListsSheet.SheetOf", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Reads and validates one code-list sheet, all the spaces it holds at once : every
'                   code present, listed once within its space, within the lengths of that space ;
'                   dates empty or "YYYY-MM-DD" ; language headers numeric and distinct
'-- Prerequisites : the index is built, and the sheet is one it indexed
'-- Invoked       : Me>EnsureLoaded
'-- Args          : oSheet - the code-list sheet
'-- N.B           : the lists are product data : a fault raises, nothing is skipped, and the cache is
'                   dropped so that a second call does not serve a half-read sheet
'-- N.B           : the last row is found from the bottom of the code column : End(xlDown) from a single
'                   filled cell jumps to the next block (the trap fmodRangesFunctions states), and GetBlockAsArray
'                   is therefore given its last row. Its array starts at the code-space column : indexes
'                   are shifted by ceRNG_CDLIST_COL_CODESPACE
'----------------------------------------------------------
Private Sub ReadSheet(ByRef oSheet As Worksheet)

    On Error GoTo ErrH:

Dim dctCodes    As gpcDictionary
Dim dctCols     As gpcDictionary
Dim dctDeclared As gpcDictionary
Dim avRows      As Variant
Dim avRow()     As Variant
Dim avSpaces    As Variant
Dim vCell       As Variant, vSpace As Variant
Dim sSpace      As String, sCode As String, sHeader As String
Dim lLastRow    As Long, lLastCol As Long
Dim i           As Long, j As Long

    cdctReadSheets.Add oSheet.CodeName, True

'---- the spaces this sheet declares, indexed already : a row may name no other
    Set dctDeclared = New gpcDictionary
    avSpaces = Split(UCase$(Trim$(CStr( _
        oSheet.Cells(ceRNG_CDLIST_ROW_META_CODESPACES, ceRNG_CDLIST_COL_META).Value2 & vbNullString))), _
        ThisWorkbook.PROJECTFIELDSPLITTER)
    For i = LBound(avSpaces) To UBound(avSpaces)
        sSpace = Trim$(avSpaces(i))
        If Len(sSpace) > 0 Then
            If Not dctDeclared.Exists(sSpace) Then dctDeclared.Add sSpace, New gpcDictionary
            If Not cdctLangCols.Exists(sSpace) Then cdctLangCols.Add sSpace, New gpcDictionary
        End If
    Next i

'---- the language columns, read by header : their order is a convention, never a contract
    lLastCol = oSheet.Cells(ceRNG_CDLIST_ROW_HEADER, oSheet.Columns.Count).End(xlToLeft).Column
    If lLastCol < ceRNG_CDLIST_COL_VALIDTO Then RaiseInvalid oSheet, "has no table header"
    Set dctCols = New gpcDictionary
    For j = ceRNG_CDLIST_COL_FIRSTLANG To lLastCol
        sHeader = Trim$(CStr(oSheet.Cells(ceRNG_CDLIST_ROW_HEADER, j).Value2 & vbNullString))
        If Len(sHeader) = 0 Then RaiseInvalid oSheet, "leaves the header of column " & j & " empty"
        If Not IsNumeric(sHeader) Then _
            RaiseInvalid oSheet, "heads column " & j & " with '" & sHeader & "', which is not a language code"
        If dctCols.Exists(sHeader) Then RaiseInvalid oSheet, "heads two columns with the language '" & sHeader & "'"
        dctCols.Add sHeader, j
    Next j
    For Each vSpace In dctDeclared.Keys
        Set cdctLangCols.Item(CStr(vSpace)) = dctCols
    Next vSpace

'---- the codes
    lLastRow = oSheet.Cells(oSheet.Rows.Count, ceRNG_CDLIST_COL_CODE).End(xlUp).Row
    If lLastRow >= ceRNG_CDLIST_ROW_FIRSTDATA Then
        avRows = fmodRangesFunctions.GetBlockAsArray( _
                    oSheet, _
                    ceRNG_CDLIST_ROW_FIRSTDATA, ceRNG_CDLIST_COL_CODESPACE, _
                    lLastRow, lLastCol)
        For i = LBound(avRows, 1) To UBound(avRows, 1)
            sSpace = UCase$(Trim$(CStr(avRows(i, 1) & vbNullString)))
            sCode = Trim$(CStr(avRows(i, ceRNG_CDLIST_COL_CODE - ceRNG_CDLIST_COL_CODESPACE + 1) & vbNullString))
            If Len(sSpace) = 0 Then _
                RaiseInvalid oSheet, "names no code space on row " & (i + ceRNG_CDLIST_ROW_FIRSTDATA - 1)
            If Not dctDeclared.Exists(sSpace) Then _
                RaiseInvalid oSheet, "holds a row of '" & sSpace & "', a space it does not declare"
            If Len(sCode) = 0 Then _
                RaiseInvalid oSheet, "has no code on row " & (i + ceRNG_CDLIST_ROW_FIRSTDATA - 1)

            Set dctCodes = dctDeclared.Item(sSpace)
            If dctCodes.Exists(sCode) Then _
                RaiseInvalid oSheet, "lists code '" & sCode & "' of '" & sSpace & "' twice"
            With ThisWorkbook.Maps.MapsCodeSpacesSheet
                If Len(sCode) < .GetCodeLengthMin(sSpace) Or Len(sCode) > .GetCodeLengthMax(sSpace) Then _
                    RaiseInvalid oSheet, "lists code '" & sCode & "', outside the lengths of '" & sSpace & "'"
            End With

            ReDim avRow(ceRNG_CDLIST_COL_LABEL To lLastCol)
            For j = ceRNG_CDLIST_COL_LABEL To lLastCol
                vCell = avRows(i, j - ceRNG_CDLIST_COL_CODESPACE + 1)
                '-- a validity cell that a paste turned into a real date comes back as ISO text ;
                '   a malformed string is still refused below
                avRow(j) = fmodRangesFunctions.CellValueAsText(vCell)
            Next j

            If Not (IsIsoDateOrEmpty(CStr(avRow(ceRNG_CDLIST_COL_VALIDFROM))) _
                    And IsIsoDateOrEmpty(CStr(avRow(ceRNG_CDLIST_COL_VALIDTO)))) Then _
                RaiseInvalid oSheet, "gives code '" & sCode & "' a date that is not ""YYYY-MM-DD"" (a cell Excel turned into a date ?)"

            dctCodes.Add sCode, avRow
        Next i
    End If

'---- into the cache, one entry per space : a declared space holding no row is a broken declaration
    For Each vSpace In dctDeclared.Keys
        Set dctCodes = dctDeclared.Item(CStr(vSpace))
        If dctCodes.Count = 0 Then _
            RaiseInvalid oSheet, "declares '" & CStr(vSpace) & "' but holds no code of it"
        cdctLists.Add CStr(vSpace), dctCodes
        i = 0
        For Each vCell In dctCodes.Keys
            avRow = dctCodes.Item(CStr(vCell))
            If Len(avRow(ceRNG_CDLIST_COL_VALIDTO)) = 0 Then i = i + 1
        Next vCell
        cdctCurrentCounts.Add CStr(vSpace), i
    Next vSpace

    Exit Sub

ErrH:
    Dim lErrN As Long, sErrSrc As String, sErrDesc As String, lErrLine As Long
    lErrN = Err.Number: sErrSrc = Err.Source: sErrDesc = Err.Description: lErrLine = Erl
    ClearCache
    fmodErrors_RaiseError lErrN, sErrSrc, "mxMapsCodeListsSheet.ReadSheet", sErrDesc, lErrLine

End Sub

'----------------------------------------------------------
'-- Purpose       : The codes of a space that must have a list
'-- Prerequisites : none - builds the index and reads the sheet if needed
'-- Invoked       : Me>CodeStatus
'-- Returns       : the cached dictionary (code -> row) ; raises peERR_ERRHDL_CODENBR_CODELISTMISSING without a list
'----------------------------------------------------------
Private Function CodesOf(ByVal sCodeSpace As String) As gpcDictionary

    On Error GoTo ErrH:

Dim sSpace As String

    sSpace = UCase$(Trim$(sCodeSpace))
    If Not EnsureLoaded(sSpace) Then _
        Err.Raise peERR_ERRHDL_CODENBR_CODELISTMISSING, "mxMapsCodeListsSheet.CodesOf", _
            "No code list covers the code space '" & sSpace & "'."
    
    Set CodesOf = cdctLists.Item(sSpace)

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsCodeListsSheet.CodesOf", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : The row of a code, for the tolerant getters
'-- Prerequisites : none - builds the index and reads the sheet if needed
'-- Invoked       : Me>GetCodeLabel, >GetCodeValidTo, >GetLocalizedCodeLabel, >GetParentCode
'-- Returns       : the row array ; Empty when the space has no list or the code is unknown
'----------------------------------------------------------
Private Function CodeRow(ByVal sCodeSpace As String, ByVal sCode As String) As Variant

    On Error GoTo ErrH:

Dim dctCodes    As gpcDictionary
Dim sSpace      As String

    sSpace = UCase$(Trim$(sCodeSpace))
    If Not EnsureLoaded(sSpace) Then Exit Function
    Set dctCodes = cdctLists.Item(sSpace)
    sCode = Trim$(sCode)
    If dctCodes.Exists(sCode) Then CodeRow = dctCodes.Item(sCode)

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsCodeListsSheet.CodeRow", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : True for an empty string or a "YYYY-MM-DD" date
'-- Invoked       : Me>ReadSheet
'----------------------------------------------------------
Private Function IsIsoDateOrEmpty(ByVal sDate As String) As Boolean
    IsIsoDateOrEmpty = (Len(sDate) = 0) Or (sDate Like "####-##-##")
End Function

'----------------------------------------------------------
'-- Purpose       : Raises the code-list data fault, naming the sheet, its library and what is wrong
'-- Invoked       : Me>BuildIndex, >ReadSheet
'----------------------------------------------------------
Private Sub RaiseInvalid(ByVal oSheet As Worksheet, ByVal sWhat As String)
    Err.Raise peERR_ERRHDL_CODENBR_CODELISTINVALID, "mxMapsCodeListsSheet.ReadSheet", _
        "Code list '" & oSheet.Name & "' (" & oSheet.Parent.Name & ") " & sWhat & "."
End Sub
