VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "mxMapsTranslationAuthoring"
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
' Class name    : mxMapsTranslationAuthoring
' Hierarchy     : ThisWorkbook > mxMaps > mxMapsTranslationAuthoring
' Purpose       : Authors the translation matrices of map sources and groups lists (MapT / GrpT
'                 sheets) : builds a seeded draft in the active workbook - a new matrix - or an editing
'                 copy of an existing one, checks it, and writes it into the owner's library when the
'                 translation is finalized - creating and linking a new matrix only then -, or discards
'                 it ; carries a matrix over to a derived source
' Depends on    : mxMaps, mxMapsLibraries, mxMapsSheets, mxMapsGroupsListSheet, mxMapsLocalizer,
'                 mxMapSourceSheet
'
'------------------------------------------------------------------------------


'--------------------------------------
' Enumerations
'--------------------------------------
' Private Enum ceRNG_TRNSMX_COL                                                        : columns of a MapT / GrpT translation sheet
' Private Enum ceRNG_TRNSMX_ROW                                                        : rows of a MapT / GrpT translation sheet
'--------------------------------------

'--------------------------------------
' Methods
'--------------------------------------
'
' === Map source and groups lists translation-matrix authoring ===
' Public  CreateTranslationMatrix       (ByVal eType As peOBJ_MTYPES_SHTTYPES, _
'                                        ByVal sOwnerCodeName As String, _
'                                        Optional ByVal bSilent As Boolean)             : builds the seeded draft of a new matrix - nothing written in the library
' Public  DeriveTranslationMatrix       (ByRef oOriginalSheet As Worksheet, _
'                                        ByRef oNewSheet As Worksheet) As Boolean       : carries a source's matrix over to its derived copy
' Public  PendingTranslationMatrixName  () As String                                    : codename of the draft being edited, or ""
' Public  ControlTranslationMatrix      (ByVal sMatrixSheetName As String) As Boolean   : pre-import check (language gaps, untranslated cells) ; True = go
' Public  ImportTranslationMatrixToAddIn(ByVal sDraftCode As String)                    : writes the draft into its matrix - creating and linking a new one
' Public  DiscardTranslationMatrix      ()                                              : drops the draft and the editing state
' Public  GuardTranslationMatrixOnClose (ByVal wb As Workbook, ByRef Cancel As Boolean) : on close : imports, discards, or cancels
' Public  IsDraftSheet                  (ByVal oSheet As Object) As Boolean             : whether a sheet is the draft being edited
' Public  ReleaseDraftOnDelete          (ByVal oSheet As Worksheet)                     : forgets the editing state when its draft is deleted by hand
' Private ResetEditingState             ()                                              : forgets the whole editing state
' Private MatrixSheetName               (ByVal eType As peOBJ_MTYPES_SHTTYPES, _
'                                        ByVal sOwnerName As String, _
'                                        ByRef oDestWbk As Workbook) As String          : a free "T_<stem>" / "GT_<stem>" sheet name
' Public  GetEditableTranslationMatrices(ByVal eOwnerType As peOBJ_MTYPES_SHTTYPES) _
'                                                                            As Variant : the user-editable matrices of one owner type
' Public  GetOwnersWithoutTranslationMatrix _
'                                       (ByVal eOwnerType As peOBJ_MTYPES_SHTTYPES) _
'                                                                            As Variant : the owners of one type that carry no matrix
' Public  EditTranslationMatrix         (ByRef oOwnerWorkbook As Workbook, _
'                                        ByVal sMatrixCodeName As String)               : re-opens an existing matrix for editing
' Public  MatrixLanguages               (ByVal sLibraryUID As String, _
'                                        ByVal sMatrixCodeName As String) As Variant    : the language codes of a matrix header
' Public  MatrixEntries                 (ByRef oOwnerWorkbook As Workbook, _
'                                        ByVal sMatrixCodeName As String, _
'                                        ByVal sTargetLang As String) As Variant        : the entries translated into one language
' Private IsUserEditable                (ByRef oSheet As Worksheet) As Boolean          : whether the user may write to its library
' Private GetText                       (ByVal sText As String)                         : wrapper over MapsLocalizer.GetText
'--------------------------------------

Option Explicit

'----- Class constants
'-- Sheet name prefixes : a matrix takes its owner's name, the owner's prefix swapped for its own
Private Const csSOURCE_NAME_PREFIX      As String = "S_"    ' map source
Private Const csLIST_NAME_PREFIX        As String = "G_"    ' groups list
Private Const csSOURCE_MATRIX_PREFIX    As String = "T_"    ' map source matrix
Private Const csLIST_MATRIX_PREFIX      As String = "GT_"   ' groups list matrix
Private Const ciSHEET_NAME_MAXLEN       As Integer = 31     ' Excel's hard limit

Private Const csSOURCELANG              As String = "Source language"
Private Const csMAPITEMKEY              As String = "Map Item Key"
Private Const csGROUPKEY                As String = "Group Key"
Private Const csTEXTTYPE                As String = "Text Type"


'----- Class enumerations
'-- Columns of a MapT / GrpT translation sheet
Private Enum ceRNG_TRNSMX_COL
    ceRNG_TRNSMX_COL_KEY = 1           'item key
    ceRNG_TRNSMX_COL_TEXTTYPE          'text type
    ceRNG_TRNSMX_COL_FIRSTLANG         'first language column (native) ; translators append 4, 5, ...
    ceRNG_TRNSMX_COL_FIRSTTRANSLATION  'first translation column (col 3 holds the native text)
End Enum

'-- Rows of a MapT / GrpT translation sheet
Private Enum ceRNG_TRNSMX_ROW
    ceRNG_TRNSMX_ROW_HEADER = 1        'language headers row
    ceRNG_TRNSMX_ROW_FIRSTDATA         'first data row
End Enum


'----------------------------------------------------------
' Methods
'----------------------------------------------------------

'--------------------------
' Map source and groups lists translation-matrix authoring
'--------------------------

'----------------------------------------------------------
'-- Purpose       : Starts the translation matrix of a map source or a groups list : builds its draft in
'                   the active workbook, seeded with key | text type | native language, and records what
'                   it is the draft of. Nothing is written in the library : the matrix, the owner's link
'                   to it and the save all happen when the translation is finalized
'                   (Me>ImportTranslationMatrixToAddIn)
'-- Prerequisites : no other matrix is being edited ; the owner is user-editable
'-- Invoked       : mxMaps>ProcessMapSources ; mxMapsGroupsListSheet>GenerateGroupsListFromMatrix,
'                   >ProcessGroupsLists ; mxMapSourceSheet>FinalizeMapSource ;
'                   xdevMapshaper>BuildTranslationMatrixForImportedSource
'-- Args          : eType          - peOBJ_MTYPES_SHTTYPE_MAPSOURCETRANSLATION or
'                                    peOBJ_MTYPES_SHTTYPE_GROUPSTRANSLATION
'                   sOwnerCodeName - codename of the owning source or groups list
'                   bSilent        - True : no message, no offer to edit
'-- N.B           : a source that already owns a matrix is offered its edition instead : an
'                   existing matrix is a state, not a failure
'----------------------------------------------------------
Public Sub CreateTranslationMatrix( _
    ByVal eType As peOBJ_MTYPES_SHTTYPES, _
    ByVal sOwnerCodeName As String, _
    Optional ByVal bSilent As Boolean = False)

    On Error GoTo ErrH:

Dim oOwnerSheet As Worksheet, oWShtDraft As Worksheet
Dim rngSeed As Range
Dim oSrc As mxMapSourceSheet
Dim avSeed As Variant, sLang As String, sKeyHeader As String, bIsMap As Boolean, n As Long

    If Len(Me.PendingTranslationMatrixName) > 0 Then _
        Err.Raise peERR_ERRHDL_CODENBR_MATRIXALREADYEDITED, _
        "mxMapsTranslationAuthoring.CreateTranslationMatrix", "A translation matrix is already being edited."

    '-- the owner, resolved once : its workbook is where the matrix will be created, and later looked for
    Set oOwnerSheet = ThisWorkbook.Maps.MapsLibraries.SheetByCodeName(sOwnerCodeName)
    If oOwnerSheet Is Nothing Then _
        Err.Raise peERR_ERRHDL_CODENBR_SHEETNOTFOUND, _
        "mxMapsTranslationAuthoring.CreateTranslationMatrix", "'" & sOwnerCodeName & "' is in no library."


    bIsMap = (eType = peOBJ_MTYPES_SHTTYPE_MAPSOURCETRANSLATION)


    If bIsMap Then
        Set oSrc = New mxMapSourceSheet
        oSrc.SetSourceSheetIdentity oOwnerSheet
        '---- already owns one : an existing matrix is a state, not a failure. Offer to edit it rather
        '     than refusing, and never raise - the caller asked to author a matrix, and there is one
        If Len(oSrc.GetSettingsMapTranslationShtCodeName) > 0 Then
            If bSilent Then Exit Sub
            If MsgBox(GetText("MBX_USRWARNG_MSG_TEXT_MATRIXALREADYEXISTS"), _
                      vbQuestion + vbYesNo, _
                      GetText("MBX_USRWARNG_MSG_TITL_MATRIXALREADYEXISTS")) = vbYes Then _
                Me.EditTranslationMatrix oOwnerSheet.Parent, oSrc.GetSettingsMapTranslationShtCodeName
            Exit Sub
        End If
        avSeed = oSrc.Get18nMatrixSheetArray()
        sLang = oSrc.GetSettingsMapLanguage
        sKeyHeader = csMAPITEMKEY
    Else
        avSeed = ThisWorkbook.Maps.MapsGroupsListSheet.Get18nMatrixSheetArray(sOwnerCodeName)
        sLang = ThisWorkbook.Maps.MapsGroupsListSheet.GroupsListLanguage(sOwnerCodeName)
        sKeyHeader = csGROUPKEY
    End If
    '-- The first translation column must name a unique language. A source whose native labels are
    '   multilingual declares csLANG_SOURCE, which names no language at all, so the interface
    '   language stands in - the very fallback an unset setting already uses.
    If Len(sLang) = 0 Or sLang = ThisWorkbook.Maps.MapsLocalizer.SourceLanguageCode Then _
        sLang = ThisWorkbook.Maps.MapsLocalizer.Language

    '-- the matrix will follow its owner into the library : refused here rather than at the import
    If Not IsUserEditable(oOwnerSheet) Then _
        Err.Raise peERR_ERRHDL_CODENBR_NOTUSEREDITABLE, "mxMapsTranslationAuthoring.CreateTranslationMatrix", _
            "'" & sOwnerCodeName & "' belongs to the product library : derive it into your own library first."

'---- the draft, in the active workbook - the only sheet this procedure creates
    Set oWShtDraft = ThisWorkbook.Maps.MapsSheets.SetNewSheet(ActiveWorkbook, , eType)
    oWShtDraft.Name = MatrixSheetName(eType, oOwnerSheet.Name, oWShtDraft.Parent)
    oWShtDraft.Cells(ceRNG_TRNSMX_ROW_HEADER, ceRNG_TRNSMX_COL_KEY).Value2 = sKeyHeader
    oWShtDraft.Cells(ceRNG_TRNSMX_ROW_HEADER, ceRNG_TRNSMX_COL_TEXTTYPE).Value2 = csTEXTTYPE
    oWShtDraft.Cells(ceRNG_TRNSMX_ROW_HEADER, ceRNG_TRNSMX_COL_FIRSTLANG).Value2 = csSOURCELANG
    oWShtDraft.Cells(ceRNG_TRNSMX_ROW_HEADER, ceRNG_TRNSMX_COL_FIRSTTRANSLATION).Value2 = sLang
    n = UBound(avSeed, 1)
    '-- Text format on the three seeded columns, before writing : Excel parses what VBA writes
    '   into a cell. A padded numeric key ("$3") becomes the number 3 in currency format, the
    '   pad character is lost and the key then matches no sector at all. The native column is exposed the same
    '   way : a one-character ShortLabel ("3") turns into a number, and a label Excel reads as
    '   a date is destroyed outright. Formatting after the write recovers nothing.
    Set rngSeed = oWShtDraft.Range(oWShtDraft.Cells(ceRNG_TRNSMX_ROW_FIRSTDATA, ceRNG_TRNSMX_COL_KEY), _
                              oWShtDraft.Cells(ceRNG_TRNSMX_ROW_FIRSTDATA - 1 + n, ceRNG_TRNSMX_COL_FIRSTLANG))
    rngSeed.NumberFormat = "@"
    rngSeed.Value2 = avSeed

'---- what the draft is the draft of : the matrix does not exist yet, its owner does
    With ThisWorkbook.Maps
        .MatrixBeingEditedCodeName = vbNullString
        .MatrixBeingEditedCopyCodeName = oWShtDraft.CodeName
        Set .MatrixBeingEditedCopyWorkbook = oWShtDraft.Parent
        .MatrixBeingEditedOwnerCodeName = oOwnerSheet.CodeName
        Set .MatrixBeingEditedWorkbook = oOwnerSheet.Parent
        .MatrixBeingEditedIsNew = True
    End With

    If Not bSilent Then MsgBox GetText("PJT_EDTMXSHT_MSG_TEXT_TRANSMATRIXCREATED"), vbInformation, GetText("PJT_EDTMXSHT_MSG_TITL_TRANSMATRIXCREATED")

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsTranslationAuthoring.CreateTranslationMatrix", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Copies the translation matrix of an original owner - a map source or a groups list -
'                   onto its derived copy, in the derived copy's own library, and repoints it
'-- Prerequisites : oNewSheet is the derived owner, already moved into its library
'-- Invoked       : mxMapSourceSheet>FinalizeMapSource ; mxMapsGroupsListSheet>SaveGroupsListCopy
'-- Args          : oOriginalSheet - the owner the copy was derived from ; Nothing : the pointer is cleared
'                   oNewSheet      - the derived owner, as the caller found it in its target library
'-- Returns       : True when a matrix was actually derived
'-- N.B           : a derived owner is a copy, so it inherits its original's pointer, into another
'                   library. Either the matrix follows, or the pointer is cleared : never a dangling
'                   reference, which would look like a matrix that cannot be reached
'-- N.B           : the two owners keep their pointer apart : a source in its settings block, a list in
'                   its metadata cell, read on the sheet
'                   (mxMapsGroupsListSheet>ListSheetTranslationCodeName), since a codename would answer
'                   the first homonym. A matrix holds no pointer back to its owner
'-- N.B           : for a list, the caller saves the library afterwards
'----------------------------------------------------------
Public Function DeriveTranslationMatrix( _
        ByRef oOriginalSheet As Worksheet, _
        ByRef oNewSheet As Worksheet) As Boolean

    On Error GoTo ErrH:

Dim oOriginalSrc    As mxMapSourceSheet
Dim oNewSrc         As mxMapSourceSheet
Dim oMatrixSheet    As Worksheet
Dim oCopiedMatrix   As Worksheet
Dim sMatrixCode     As String
Dim sLibraryUID     As String
Dim bList           As Boolean
Dim eMatrixType     As peOBJ_MTYPES_SHTTYPES

'---- Sets variables
    If oNewSheet Is Nothing Then Exit Function
    bList = ThisWorkbook.Maps.MapsSheets.IsAGroupsListSheet(oNewSheet.CodeName)
    If Not bList Then
        Set oNewSrc = New mxMapSourceSheet
        oNewSrc.SetSourceSheetIdentity oNewSheet
    End If

'---- what the original owns, read on the original itself
    If oOriginalSheet Is Nothing Then GoTo ClearPointer:
    If bList Then
        sMatrixCode = ThisWorkbook.Maps.MapsGroupsListSheet.ListSheetTranslationCodeName(oOriginalSheet)
        sLibraryUID = ThisWorkbook.Maps.MapsLibraries.LibraryUIDOfSheet(oOriginalSheet)
    Else
        Set oOriginalSrc = New mxMapSourceSheet
        oOriginalSrc.SetSourceSheetIdentity oOriginalSheet
        sMatrixCode = oOriginalSrc.GetSettingsMapTranslationShtCodeName
        sLibraryUID = oOriginalSrc.SourceLibraryUID
    End If
    If Len(sMatrixCode) = 0 Then GoTo ClearPointer:

    Set oMatrixSheet = ThisWorkbook.Maps.MapsLibraries.SheetByKey(sLibraryUID, sMatrixCode)
    If oMatrixSheet Is Nothing Then GoTo ClearPointer:

'---- the matrix follows into the derived owner's own library
    Set oCopiedMatrix = ThisWorkbook.Maps.MapsSheets.CopySheetTo(oMatrixSheet, oNewSheet.Parent, , _
        ThisWorkbook.Maps.MapsLibraries.NewCodeName( _
            ThisWorkbook.Maps.MapsSheets.CodeNamePrefixOf(oMatrixSheet.CodeName), oNewSheet.Parent))
    If bList Then
        eMatrixType = peOBJ_MTYPES_SHTTYPE_GROUPSTRANSLATION
    Else
        eMatrixType = peOBJ_MTYPES_SHTTYPE_MAPSOURCETRANSLATION
    End If
    oCopiedMatrix.Name = MatrixSheetName(eMatrixType, oNewSheet.Name, oNewSheet.Parent)
    If bList Then
        ThisWorkbook.Maps.MapsGroupsListSheet.SetListSheetTranslationCodeName oNewSheet, oCopiedMatrix.CodeName
    Else
        oNewSrc.SetSettingsMapTranslationShtCodeName oCopiedMatrix.CodeName
    End If
    ThisWorkbook.Maps.MapsLibraries.LibraryOfSheet(oNewSheet).SaveLibrary
    
    DeriveTranslationMatrix = True
    Exit Function

ClearPointer:
'---- nothing to carry over : the inherited pointer must not survive, it names a sheet of another library
    If bList Then
        ThisWorkbook.Maps.MapsGroupsListSheet.SetListSheetTranslationCodeName oNewSheet, vbNullString
    Else
        oNewSrc.SetSettingsMapTranslationShtCodeName vbNullString
    End If

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsTranslationAuthoring.DeriveTranslationMatrix", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Codename of the draft being edited - the editing copy of a matrix, or the draft of
'                   a new one - or "" when none
'-- Prerequisites : none
'-- Invoked       : Me>CreateTranslationMatrix, >EditTranslationMatrix, >GuardTranslationMatrixOnClose ;
'                   mmodCustomRibbon>RCbAddTranslationMatrix, >RCbAddTranslationMatrixGetEnabled,
'                   >RCbControlMapSourceGetEnabled, >RCbDiscardTranslationMatrixGetEnabled,
'                   >RCbFinalizeMapSourceGetEnabled, >RCbTestMapDrawingGetEnabled
'-- Returns       : the draft's codename, or ""
'-- N.B           : the draft, not the matrix : a new matrix has no codename until it is finalized, and
'                   the draft is what the ribbon's import and discard act on
'----------------------------------------------------------
Public Function PendingTranslationMatrixName() As String

    On Error GoTo ErrH:

    PendingTranslationMatrixName = ThisWorkbook.Maps.MatrixBeingEditedCopyCodeName

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsTranslationAuthoring.PendingTranslationMatrixName", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Checks translation matrix before adding it to add-in :
'                   declared languages, missing from LocalizedStrings + untranslated cells, then asks the user
'-- Prerequisites : a draft is being edited (Me>PendingTranslationMatrixName)
'-- Invoked       : Me>GuardTranslationMatrixOnClose ; mmodCustomRibbon>RCbAddTranslationMatrix
'-- Args          : sMatrixSheetName - the matrix sheet to check
'-- Returns       : True to proceed with the move
'----------------------------------------------------------
Public Function ControlTranslationMatrix(ByVal sMatrixSheetName As String) As Boolean

    On Error GoTo ErrH:

Dim ws            As Worksheet
Dim avI18n        As Variant
Dim sLang         As String, sGaps As String, sMsg As String
Dim lUntranslated As Long
Dim i             As Long, j As Long

    ControlTranslationMatrix = False
'-- the draft, in its own workbook - not whichever is active when the button is pressed - and under
'   its own codename, which Excel may have changed when it landed there
    Set ws = ThisWorkbook.Maps.MapsSheets.SetRequiredSheetByCodeName( _
                 ThisWorkbook.Maps.MatrixBeingEditedCopyWorkbook, ThisWorkbook.Maps.MatrixBeingEditedCopyCodeName)
    avI18n = ws.UsedRange.Value

'---- Declared languages missing from LocalizedStrings (chrome falls back to the interface)
    '-- Translation columns only : column 3 is the native text, not a language whose chrome could
    '   be missing from LocalizedStrings
    sGaps = vbNullString
    For j = ceRNG_TRNSMX_COL_FIRSTTRANSLATION To UBound(avI18n, 2)
        sLang = CStr(avI18n(ceRNG_TRNSMX_ROW_HEADER, j))
        If Len(sLang) > 0 And Not ThisWorkbook.Maps.MapsLocalizer.LocalizedStringsTable.ContainsList(sLang) Then _
            sGaps = sGaps & IIf(Len(sGaps) > 0, ", ", vbNullString) & ThisWorkbook.Maps.MapsLocalizer.GetLanguageLabel(sLang)
    Next j

'---- Untranslated cells : translation columns only (the native column is not a translation)
    lUntranslated = 0
    For i = ceRNG_TRNSMX_ROW_FIRSTDATA To UBound(avI18n, 1)
        For j = ceRNG_TRNSMX_COL_FIRSTTRANSLATION To UBound(avI18n, 2)
            If Len(CStr(avI18n(ceRNG_TRNSMX_ROW_HEADER, j))) > 0 And Len(CStr(avI18n(i, j))) = 0 Then lUntranslated = lUntranslated + 1
        Next j
    Next i

'---- Report + decision
    If Len(sGaps) = 0 And lUntranslated = 0 Then ControlTranslationMatrix = True: Exit Function

    sMsg = vbNullString
    If Len(sGaps) > 0 Then sMsg = sMsg & GetText("PJT_EDTMXSHT_MSG_TEXT_CHROMELANGGAP") & vbCrLf & sGaps & vbCrLf & vbCrLf
    If lUntranslated > 0 Then sMsg = sMsg & GetText("PJT_EDTMXSHT_MSG_TEXT_MATRIXUNTRANSLATED") & lUntranslated & vbCrLf & vbCrLf
    sMsg = sMsg & GetText("PJT_EDTMXSHT_MSG_TEXT_MATRIXMOVEANYWAY")

    ControlTranslationMatrix = (MsgBox(sMsg, vbQuestion + vbYesNo, GetText("PJT_EDTMXSHT_MSG_TITL_MATRIXCONTROL")) = vbYes)

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsTranslationAuthoring.ControlTranslationMatrix", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Finalizes the translation : writes the draft into its matrix - creating the matrix
'                   in its owner's workbook and linking the owner to it when the matrix is new -,
'                   deletes the draft and saves the matrix's library
'-- Prerequisites : sDraftCode is the draft being edited (Me>PendingTranslationMatrixName)
'-- Invoked       : Me>GuardTranslationMatrixOnClose ; mmodCustomRibbon>RCbAddTranslationMatrix
'-- Args          : sDraftCode - codename of the draft
'-- N.B           : the editing state is read once, into locals : deleting the draft fires
'                   SheetBeforeDelete, which resets it (Me>ReleaseDraftOnDelete)
'-- N.B           : a new matrix that fails half-way - created but not yet linked - is removed, so a
'                   failure never leaves an orphan in the library
'----------------------------------------------------------
Public Sub ImportTranslationMatrixToAddIn(ByVal sDraftCode As String)

    On Error GoTo ErrH:

Dim wsDraft     As Worksheet, wsMtx As Worksheet, oOwnerSheet As Worksheet
Dim oSrc        As mxMapSourceSheet
Dim wbDraft     As Workbook, wbMtx As Workbook
Dim rng         As Range
Dim sMtxCode    As String, sOwnerCode As String
Dim eType       As peOBJ_MTYPES_SHTTYPES
Dim bIsNew      As Boolean, bHalfMade As Boolean

    Dim mxShtSwitchHold As mxMapsSheetSwitchByCodeHold
    Set mxShtSwitchHold = ThisWorkbook.Maps.BeginSheetSwitchByCodeHold

    With ThisWorkbook.Maps

    If Len(sDraftCode) = 0 Or sDraftCode <> .MatrixBeingEditedCopyCodeName Then _
        Err.Raise peERR_ERRHDL_CODENBR_MATRIXIMPORTFAILED, "mxMapsTranslationAuthoring.ImportTranslationMatrixToAddIn", _
            "'" & sDraftCode & "' is not the draft being edited."

    Set wbDraft = .MatrixBeingEditedCopyWorkbook
    Set wbMtx = .MatrixBeingEditedWorkbook
    sMtxCode = .MatrixBeingEditedCodeName
    sOwnerCode = .MatrixBeingEditedOwnerCodeName
    bIsNew = .MatrixBeingEditedIsNew
    If wbDraft Is Nothing Or wbMtx Is Nothing Then _
        Err.Raise peERR_ERRHDL_CODENBR_MATRIXIMPORTFAILED, "mxMapsTranslationAuthoring.ImportTranslationMatrixToAddIn", _
            "The workbooks of the draft '" & sDraftCode & "' are not known."
    Set wsDraft = .MapsSheets.SetRequiredSheetByCodeName(wbDraft, sDraftCode)

    If bIsNew Then
        '-- nothing exists yet : the matrix is created here, next to its owner
        Set oOwnerSheet = .MapsSheets.SetRequiredSheetByCodeName(wbMtx, sOwnerCode)
        If .MapsSheets.IsAMapTranslationSheet(sDraftCode) Then
            eType = peOBJ_MTYPES_SHTTYPE_MAPSOURCETRANSLATION
        Else
            eType = peOBJ_MTYPES_SHTTYPE_GROUPSTRANSLATION
        End If
        Set wsMtx = .MapsSheets.SetNewSheet(wbMtx, , eType, _
            .MapsLibraries.NewCodeName(.MapsSheets.GetSheetCodeNamePrefixFromSheetType(eType), wbMtx))
        bHalfMade = True
        wsMtx.Name = MatrixSheetName(eType, oOwnerSheet.Name, wbMtx)
    Else
        Set wsMtx = .MapsSheets.SetRequiredSheetByCodeName(wbMtx, sMtxCode)
    End If

    End With

    Set rng = wsDraft.UsedRange
    wsMtx.Cells.Clear
    '-- Cells.Clear wipes formats too, including the text format the seeded columns were given :
    '   without restoring it here, Excel re-parses what VBA writes and a padded key ("$3") comes
    '   back as the number 3 in currency format.
    wsMtx.Range(rng.Address).NumberFormat = "@"
    wsMtx.Range(rng.Address).Value2 = rng.Value2

'---- the owner points to its matrix once there is one to point to
    If bIsNew Then
        If eType = peOBJ_MTYPES_SHTTYPE_MAPSOURCETRANSLATION Then
            Set oSrc = New mxMapSourceSheet
            oSrc.SetSourceSheetIdentity oOwnerSheet
            oSrc.SetSettingsMapTranslationShtCodeName wsMtx.CodeName
        Else
            ThisWorkbook.Maps.MapsGroupsListSheet.SetGroupsListTranslationSheetCodeName sOwnerCode, wsMtx.CodeName
        End If
        bHalfMade = False
    End If

    Application.DisplayAlerts = False
    wsDraft.Delete
    Application.DisplayAlerts = True
    ResetEditingState

'-- saves the library the matrix actually lives in - that one, not the first library of its role
    ThisWorkbook.Maps.MapsLibraries.LibraryOfSheet(wsMtx).SaveLibrary

    MsgBox GetText("PJT_EDTMXSHT_MSG_TEXT_MATRIXMOVED"), vbInformation, GetText("PJT_EDTMXSHT_MSG_TITL_MATRIXMOVED")

    Exit Sub

ErrH:
    Dim lErrN As Long, sErrSrc As String, sErrDesc As String, lErrLine As Long
    lErrN = Err.Number: sErrSrc = Err.Source: sErrDesc = Err.Description: lErrLine = Erl
    On Error Resume Next
    Application.DisplayAlerts = False
    If bHalfMade Then wsMtx.Delete
    Application.DisplayAlerts = True
    ResetEditingState
    On Error GoTo 0
    fmodErrors_RaiseError lErrN, sErrSrc, "mxMapsTranslationAuthoring.ImportTranslationMatrixToAddIn", sErrDesc, lErrLine

End Sub

'----------------------------------------------------------
'-- Purpose       : Abandons the matrix being edited : deletes its draft, and forgets the editing state
'-- Prerequisites : none - does nothing when no matrix is being edited
'-- Invoked       : Me>GuardTranslationMatrixOnClose ; mmodCustomRibbon>RCbDiscardTranslationMatrix
'-- Args          : none
'-- N.B           : nothing else to undo : a new matrix is written to its library, and an edited one
'                   rewritten, only when the translation is finalized
'----------------------------------------------------------
Public Sub DiscardTranslationMatrix()

    On Error GoTo ErrH:

Dim wsDraft     As Worksheet
Dim wbDraft     As Workbook
Dim sDraftCode  As String

    Dim mxShtSwitchHold As mxMapsSheetSwitchByCodeHold
    Set mxShtSwitchHold = ThisWorkbook.Maps.BeginSheetSwitchByCodeHold

    sDraftCode = ThisWorkbook.Maps.MatrixBeingEditedCopyCodeName
    If Len(sDraftCode) = 0 Then Exit Sub
    Set wbDraft = ThisWorkbook.Maps.MatrixBeingEditedCopyWorkbook

'---- the draft, under its own codename and in its own workbook ; already gone : nothing to delete
    If Not wbDraft Is Nothing Then Set wsDraft = ThisWorkbook.Maps.MapsSheets.SetSheetByCodeName(wbDraft, sDraftCode)
    If Not wsDraft Is Nothing Then
        Application.DisplayAlerts = False
        wsDraft.Delete
        Application.DisplayAlerts = True
    End If

    ResetEditingState

    Exit Sub

ErrH:
    Dim lErrN As Long, sErrSrc As String, sErrDesc As String, lErrLine As Long
    lErrN = Err.Number: sErrSrc = Err.Source: sErrDesc = Err.Description: lErrLine = Erl
    On Error Resume Next
    Application.DisplayAlerts = True
    ResetEditingState
    On Error GoTo 0
    fmodErrors_RaiseError lErrN, sErrSrc, "mxMapsTranslationAuthoring.DiscardTranslationMatrix", sErrDesc, lErrLine

End Sub

'----------------------------------------------------------
'-- Purpose       : On a workbook close, asks what to do with a matrix draft still pending in it :
'                   import it, discard it, or cancel the close
'-- Prerequisites : none - does nothing when no matrix is being edited, or when wb holds no draft
'-- Invoked       : ThisWorkbook>Workbook_BeforeClose ; mxAppEventsManager>coAppEvent_WorkbookBeforeClose
'-- Args          : wb     - the workbook being closed
'                   Cancel - [in/out] the close event's Cancel flag
'-- N.B           : the close stays cancelled while a matrix is still pending after the answer
'-- N.B           : the draft's workbook is what is compared, not the matrix's codename, which Excel may
'                   have renumbered in the draft. The add-in closing (Excel quitting) always asks
'----------------------------------------------------------
Public Sub GuardTranslationMatrixOnClose(ByVal wb As Workbook, ByRef Cancel As Boolean)

    On Error GoTo ErrH:

Dim sDraftCode As String

    sDraftCode = Me.PendingTranslationMatrixName
    If Len(sDraftCode) = 0 Then Exit Sub

    If wb.Name <> ThisWorkbook.Name Then
        If ThisWorkbook.Maps.MatrixBeingEditedCopyWorkbook Is Nothing Then Exit Sub
        If Not wb Is ThisWorkbook.Maps.MatrixBeingEditedCopyWorkbook Then Exit Sub
    End If

    Select Case MsgBox(GetText("PJT_EDTMXSHT_MSG_TEXT_MATRIXPENDINGONCLOSE"), vbYesNoCancel + vbExclamation)
        Case vbYes
            If Me.ControlTranslationMatrix(sDraftCode) Then Me.ImportTranslationMatrixToAddIn sDraftCode
        Case vbNo
            Me.DiscardTranslationMatrix
        Case vbCancel
            Cancel = True
    End Select

    If Len(Me.PendingTranslationMatrixName) > 0 Then Cancel = True

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsTranslationAuthoring.GuardTranslationMatrixOnClose", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Whether a sheet is the draft being edited - identified by its workbook and codename
'-- Prerequisites : none
'-- Invoked       : Me>ReleaseDraftOnDelete ; mmodCustomRibbon>RCbNewMapSourceGetVisible
'-- Args          : oSheet - any sheet (a chart sheet answers False)
'-- Returns       : True when oSheet is the draft, False otherwise or when no draft is being edited
'----------------------------------------------------------
Public Function IsDraftSheet(ByVal oSheet As Object) As Boolean

    On Error GoTo ErrH:

    If oSheet Is Nothing Then Exit Function
    If Not TypeOf oSheet Is Worksheet Then Exit Function

    With ThisWorkbook.Maps
        If Len(.MatrixBeingEditedCopyCodeName) = 0 Then Exit Function
        If .MatrixBeingEditedCopyWorkbook Is Nothing Then Exit Function
        If Not oSheet.Parent Is .MatrixBeingEditedCopyWorkbook Then Exit Function
        IsDraftSheet = (oSheet.CodeName = .MatrixBeingEditedCopyCodeName)
    End With

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsTranslationAuthoring.IsDraftSheet", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Forgets the editing state when its draft is deleted by hand : nothing was written
'                   for a new matrix, an edited one keeps its library content - only the state goes,
'                   and the ribbon's import and discard grey out at the next sheet activation
'-- Prerequisites : none - does nothing unless oSheet is the draft being edited
'-- Invoked       : mxAppEventsManager>coAppEvent_SheetBeforeDelete
'-- Args          : oSheet - the sheet about to be deleted
'-- N.B           : fires for this module's own deletions too (import, discard) : harmless, both reset
'                   the state right after - which is why the import reads the state into locals first
'-- N.B           : the event fires before the deletion ; if Excel's confirmation is then cancelled, the
'                   draft survives without an editing state - inert, to be deleted by hand. Not verified :
'                   whether SheetBeforeDelete fires before or after that confirmation
'----------------------------------------------------------
Public Sub ReleaseDraftOnDelete(ByVal oSheet As Worksheet)

    On Error GoTo ErrH:

    If Not Me.IsDraftSheet(oSheet) Then Exit Sub

    ResetEditingState

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsTranslationAuthoring.ReleaseDraftOnDelete", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Forgets the whole editing state : one place, six properties
'-- Prerequisites : none
'-- Invoked       : Me>DiscardTranslationMatrix, >ImportTranslationMatrixToAddIn, >ReleaseDraftOnDelete
'-- Args          : none
'----------------------------------------------------------
Private Sub ResetEditingState()

    On Error GoTo ErrH:

    With ThisWorkbook.Maps
        .MatrixBeingEditedCodeName = vbNullString
        .MatrixBeingEditedCopyCodeName = vbNullString
        .MatrixBeingEditedOwnerCodeName = vbNullString
        Set .MatrixBeingEditedWorkbook = Nothing
        Set .MatrixBeingEditedCopyWorkbook = Nothing
        .MatrixBeingEditedIsNew = False
    End With

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsTranslationAuthoring.ResetEditingState", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : The visible name for a translation matrix : its owner's name with the owner's prefix
'                   swapped for the matrix one (S_ -> T_, G_ -> GT_), truncated to Excel's 31-char limit
'                   and disambiguated on collision
'-- Prerequisites : none
'-- Invoked       : Me>CreateTranslationMatrix, >DeriveTranslationMatrix, >ImportTranslationMatrixToAddIn
'-- Args          : eType      - peOBJ_MTYPES_SHTTYPE_MAPSOURCETRANSLATION or
'                                peOBJ_MTYPES_SHTTYPE_GROUPSTRANSLATION
'                   sOwnerName - visible name of the owning source or groups list
'                   oDestWbk   - workbook the matrix is created in
'-- Returns       : a free sheet name in oDestWbk
'-- N.B           : an owner named outside the grammar (a user library) keeps its whole name behind the
'                   matrix prefix : every matrix name starts with T_ or GT_
'-- N.B           : homonyms take " (2)", " (3)"... : a bare digit would merge into a token ending in one
'                   (L93). Past 99 homonyms the last candidate is returned as is and Excel raises on the
'                   assignment - a broken naming scheme must not pass silently
'----------------------------------------------------------
Private Function MatrixSheetName( _
    ByVal eType As peOBJ_MTYPES_SHTTYPES, _
    ByVal sOwnerName As String, _
    ByRef oDestWbk As Workbook) As String

    On Error GoTo ErrH:

Dim sOwnerPrefix    As String
Dim sMatrixPrefix   As String
Dim sStem           As String
Dim sSuffix         As String
Dim i               As Long

    Select Case eType
        Case peOBJ_MTYPES_SHTTYPE_MAPSOURCETRANSLATION
            sOwnerPrefix = csSOURCE_NAME_PREFIX
            sMatrixPrefix = csSOURCE_MATRIX_PREFIX
        Case peOBJ_MTYPES_SHTTYPE_GROUPSTRANSLATION
            sOwnerPrefix = csLIST_NAME_PREFIX
            sMatrixPrefix = csLIST_MATRIX_PREFIX
        Case Else
            Err.Raise peERR_ERRHDL_CODENBR_UNEXPECTEDACTION, "mxMapsTranslationAuthoring.MatrixSheetName", _
                "Not a translation sheet type : " & eType & "."
    End Select

    sStem = sOwnerName
    If Left$(sStem, Len(sOwnerPrefix)) = sOwnerPrefix Then sStem = Mid$(sStem, Len(sOwnerPrefix) + 1)

    For i = 1 To 99
        If i = 1 Then
            sSuffix = vbNullString
        Else
            sSuffix = " (" & CStr(i) & ")"
        End If
        MatrixSheetName = sMatrixPrefix & _
            RTrim$(Left$(sStem, ciSHEET_NAME_MAXLEN - Len(sMatrixPrefix) - Len(sSuffix))) & sSuffix
        If Not ThisWorkbook.Maps.MapsSheets.SheetExistsByName(oDestWbk, MatrixSheetName) Then Exit Function
    Next i

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsTranslationAuthoring.MatrixSheetName", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Importable/editable translation matrices of one owner kind : (label, key) per row, the
'                   key being MakeMapSourceKey of the matrix sheet - its library and codename, a codename
'                   being unique within one workbook only
'-- Prerequisites : the libraries are discovered
'-- Invoked       : ufMapeXlsmObjects>UserForm_Activate
'-- Args          : eOwnerType - peOBJ_MTYPES_SHTTYPE_MAPSOURCE or ..._GROUPS
'-- Returns       : (0..n-1, value, key) array, or Empty when none
'-- N.B           : one type at a time : editing a map source must not offer the matrices of the groups
'                   lists
'-- N.B           : driven by the matrix, not by the owner, so an orphan matrix - one whose owner
'                   was deleted - still shows and can be dealt with. Its label falls back to the
'                   sheet name : sLabel is reset on every matrix, without which an orphan
'                   inherited the label of the previous one
'----------------------------------------------------------
Public Function GetEditableTranslationMatrices( _
    ByVal eOwnerType As peOBJ_MTYPES_SHTTYPES) As Variant

    On Error GoTo ErrH:

Dim oMtxWksht   As Worksheet, oOwnerWksht As Worksheet
Dim mxMpSrc     As mxMapSourceSheet
Dim cTmp        As Collection
Dim av()        As Variant
Dim sLabel      As String, sOwnerMtxCode As String
Dim eMtxType    As peOBJ_MTYPES_SHTTYPES
Dim i           As Long

    Select Case eOwnerType
        Case peOBJ_MTYPES_SHTTYPE_MAPSOURCE: eMtxType = peOBJ_MTYPES_SHTTYPE_MAPSOURCETRANSLATION
        Case peOBJ_MTYPES_SHTTYPE_GROUPS:    eMtxType = peOBJ_MTYPES_SHTTYPE_GROUPSTRANSLATION
        Case Else: Exit Function
    End Select

    Set cTmp = New Collection
    '-- matrices and their owners live in the libraries, not in the add-in
    With ThisWorkbook.Maps.MapsLibraries
    For Each oMtxWksht In .SheetsOfTypeAcrossLibraries(eMtxType)
        If IsUserEditable(oMtxWksht) Then

            sLabel = vbNullString                    'reset per matrix : see N.B
            '-- the owner of a matrix sits in the matrix's workbook
            For Each oOwnerWksht In ThisWorkbook.Maps.MapsSheets.SheetsOfType(eOwnerType, oMtxWksht.Parent)
                If eOwnerType = peOBJ_MTYPES_SHTTYPE_MAPSOURCE Then
                    Set mxMpSrc = New mxMapSourceSheet
                    mxMpSrc.SetSourceSheetIdentity oOwnerWksht
                    sOwnerMtxCode = mxMpSrc.GetSettingsMapTranslationShtCodeName
                    If sOwnerMtxCode = oMtxWksht.CodeName Then sLabel = mxMpSrc.GetSettingsMapLabel
                Else
                    sOwnerMtxCode = ThisWorkbook.Maps.MapsGroupsListSheet _
                                        .GroupsListTranslationSheetCodeName(oOwnerWksht.CodeName)
                    If sOwnerMtxCode = oMtxWksht.CodeName Then _
                        sLabel = ThisWorkbook.Maps.MapsGroupsListSheet.GroupsListTitle(oOwnerWksht.CodeName)
                End If
                If Len(sLabel) > 0 Then Exit For
            Next

            If Len(sLabel) = 0 Then sLabel = oMtxWksht.Name       'orphan, or owner without label
            cTmp.Add Array(sLabel, .MakeMapSourceKey(oMtxWksht))
        End If
    Next
    End With

    If cTmp.Count = 0 Then GetEditableTranslationMatrices = Empty: Exit Function

    ReDim av(0 To cTmp.Count - 1, peCTL_CLSTBX_COLINDX_ALLUFS_DFLTVALUECOL To peCTL_CLSTBX_COLINDX_ALLUFS_DFLTKEYCOL)
    For i = 0 To cTmp.Count - 1
        av(i, peCTL_CLSTBX_COLINDX_ALLUFS_DFLTVALUECOL) = cTmp(i + 1)(0)
        av(i, peCTL_CLSTBX_COLINDX_ALLUFS_DFLTKEYCOL) = cTmp(i + 1)(1)
    Next

    GetEditableTranslationMatrices = av

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsTranslationAuthoring.GetEditableTranslationMatrices", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Owners of one kind that carry no translation matrix : (label, codename)
'-- Prerequisites : the libraries are discovered
'-- Invoked       : ufMapeXlsmObjects>UserForm_Activate
'-- Args          : eOwnerType - peOBJ_MTYPES_SHTTYPE_MAPSOURCE or ..._GROUPS
'-- Returns       : (0..n-1, value, key) array, or Empty when none
'-- N.B           : the twin of GetEditableTranslationMatrices, and the two must stay
'                   symmetrical : the form fills one combo from each, in the same mode
'----------------------------------------------------------
Public Function GetOwnersWithoutTranslationMatrix( _
    ByVal eOwnerType As peOBJ_MTYPES_SHTTYPES) As Variant

    On Error GoTo ErrH:

Dim oOwnerWksht As Worksheet
Dim mxMpSrc     As mxMapSourceSheet
Dim cTmp        As Collection
Dim av()        As Variant
Dim sLabel      As String, sMtxCode As String
Dim i           As Long

    If eOwnerType <> peOBJ_MTYPES_SHTTYPE_MAPSOURCE _
       And eOwnerType <> peOBJ_MTYPES_SHTTYPE_GROUPS Then Exit Function

    Set cTmp = New Collection
    For Each oOwnerWksht In ThisWorkbook.Maps.MapsLibraries.SheetsOfTypeAcrossLibraries(eOwnerType)
        If IsUserEditable(oOwnerWksht) Then

            If eOwnerType = peOBJ_MTYPES_SHTTYPE_MAPSOURCE Then
                Set mxMpSrc = New mxMapSourceSheet
                mxMpSrc.SetSourceSheetIdentity oOwnerWksht
                sMtxCode = mxMpSrc.GetSettingsMapTranslationShtCodeName
                sLabel = mxMpSrc.GetSettingsMapLabel
            Else
                sMtxCode = ThisWorkbook.Maps.MapsGroupsListSheet _
                               .GroupsListTranslationSheetCodeName(oOwnerWksht.CodeName)
                sLabel = ThisWorkbook.Maps.MapsGroupsListSheet.GroupsListTitle(oOwnerWksht.CodeName)
            End If

            If Len(sMtxCode) = 0 Then
                If Len(sLabel) = 0 Then sLabel = oOwnerWksht.Name
                cTmp.Add Array(sLabel, oOwnerWksht.CodeName)
            End If
        End If
    Next

    If cTmp.Count = 0 Then GetOwnersWithoutTranslationMatrix = Empty: Exit Function

    ReDim av(0 To cTmp.Count - 1, peCTL_CLSTBX_COLINDX_ALLUFS_DFLTVALUECOL To peCTL_CLSTBX_COLINDX_ALLUFS_DFLTKEYCOL)
    For i = 0 To cTmp.Count - 1
        av(i, peCTL_CLSTBX_COLINDX_ALLUFS_DFLTVALUECOL) = cTmp(i + 1)(0)
        av(i, peCTL_CLSTBX_COLINDX_ALLUFS_DFLTKEYCOL) = cTmp(i + 1)(1)
    Next

    GetOwnersWithoutTranslationMatrix = av

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsTranslationAuthoring.GetOwnersWithoutTranslationMatrix", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Re-opens an existing matrix for editing (ships a fresh editing copy, raises the flag)
'-- Prerequisites : none
'-- Invoked       : Me>CreateTranslationMatrix, >EditTranslationMatrixByKey
'-- Args          : oOwnerWorkbook  - the workbook holding the matrix : it is looked for there only
'                   sMatrixCodeName - codename of the matrix to edit, unique within that workbook
'----------------------------------------------------------
Public Sub EditTranslationMatrix(ByRef oOwnerWorkbook As Workbook, ByVal sMatrixCodeName As String)

    On Error GoTo ErrH:

Dim wsMtx As Worksheet, wsEdit As Worksheet

    If Len(Me.PendingTranslationMatrixName) > 0 Then _
        Err.Raise peERR_ERRHDL_CODENBR_MATRIXALREADYEDITED, "mxMapsTranslationAuthoring.EditTranslationMatrix", "A translation matrix is already being edited."

    With ThisWorkbook.Maps

    If oOwnerWorkbook Is Nothing Then _
        Err.Raise peERR_ERRHDL_CODENBR_SHEETNOTFOUND, "mxMapsTranslationAuthoring.EditTranslationMatrix", _
            "No workbook given for matrix '" & sMatrixCodeName & "'."
    Set wsMtx = .MapsSheets.SetRequiredSheetByCodeName(oOwnerWorkbook, sMatrixCodeName)
    If Not IsUserEditable(wsMtx) Then _
        Err.Raise peERR_ERRHDL_CODENBR_NOTUSEREDITABLE, "mxMapsTranslationAuthoring.EditTranslationMatrix", _
            "'" & sMatrixCodeName & "' belongs to the product library : derive its source into your own library first."
    Set wsEdit = .MapsSheets.CopySheetTo(wsMtx, ActiveWorkbook)
    .MatrixBeingEditedCodeName = wsMtx.CodeName
    .MatrixBeingEditedCopyCodeName = wsEdit.CodeName
    Set .MatrixBeingEditedCopyWorkbook = wsEdit.Parent
    .MatrixBeingEditedOwnerCodeName = vbNullString
    Set .MatrixBeingEditedWorkbook = wsMtx.Parent
    .MatrixBeingEditedIsNew = False

    End With

'---- The copy was activated before it had its codename : the ribbon reads it again
    mmodCustomRibbon.DisplayMapeXlsmTab

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsTranslationAuthoring.EditTranslationMatrix", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Re-opens an existing matrix for editing, from its composite key - the key the matrices
'                   lists carry (Me>GetEditableTranslationMatrices)
'-- Prerequisites : none
'-- Invoked       : mxMaps>ProcessMapSources ; mxMapsGroupsListSheet>ProcessGroupsLists
'-- Args          : sMatrixKey - the matrix's composite key : library UID, folder, file, codename
'----------------------------------------------------------
Public Sub EditTranslationMatrixByKey(ByVal sMatrixKey As String)

    On Error GoTo ErrH:

Dim oMtxSheet   As Worksheet
Dim sMtxUID     As String, sMtxFolder As String, sMtxFile As String, sMtxCode As String

    With ThisWorkbook.Maps.MapsLibraries
        .GetMapSourceKeyComponents sMatrixKey, sMtxUID, sMtxFolder, sMtxFile, sMtxCode
        Set oMtxSheet = .SheetByFullKey(sMtxUID, sMtxFolder, sMtxFile, sMtxCode)
    End With
    If oMtxSheet Is Nothing Then _
        Err.Raise peERR_ERRHDL_CODENBR_SHEETNOTFOUND, "mxMapsTranslationAuthoring.EditTranslationMatrixByKey", _
            "Translation matrix not found : " & sMatrixKey

    Me.EditTranslationMatrix oMtxSheet.Parent, oMtxSheet.CodeName

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsTranslationAuthoring.EditTranslationMatrixByKey", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : The language codes declared in a matrix header, native first, then translations
'-- Prerequisites : none
'-- Invoked       : mxMapsLocalizer>GetSourceAvailableLanguages
'-- Args          : sLibraryUID     - the library of the matrix's source : a matrix lives there
'                   sMatrixCodeName - codename of the matrix sheet
'-- Returns       : a 0-based array of language codes ; Empty when the sheet is missing or declares
'                   none
'-- N.B           : resolved in that one library (SheetByKey), never across all of them : the
'                   codename search opened every library in turn until it met the name, and could
'                   answer a homonym matrix of another library
'----------------------------------------------------------
Public Function MatrixLanguages(ByVal sLibraryUID As String, ByVal sMatrixCodeName As String) As Variant
    
    On Error GoTo ErrH:

Dim ws      As Worksheet
Dim cTmp    As Collection
Dim avI18n  As Variant, av() As Variant
Dim sTmp    As String
Dim i       As Long
    
    Set ws = ThisWorkbook.Maps.MapsLibraries.SheetByKey(sLibraryUID, sMatrixCodeName)
    If ws Is Nothing Then Exit Function
    
    avI18n = ws.UsedRange.Value
    Set cTmp = New Collection
    '-- Translation columns only : column 3 holds the native text and its header says
    '   "Source language", not an LCID. The source's own language is the 'Language' setting's
    '   business (code SRC), and GetMapAvailableLanguages puts that setting first.
    For i = ceRNG_TRNSMX_COL_FIRSTTRANSLATION To UBound(avI18n, 2)
        sTmp = CStr(avI18n(ceRNG_TRNSMX_ROW_HEADER, i))
        If Len(sTmp) > 0 Then cTmp.Add sTmp
    Next i
    
    If cTmp.Count = 0 Then Exit Function
    ReDim av(0 To cTmp.Count - 1)
    For i = 1 To cTmp.Count
        av(i - 1) = cTmp(i)
    Next i
    
    MatrixLanguages = av
    
    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsTranslationAuthoring.MatrixLanguages", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : The entries of a matrix translated into one language
'-- Prerequisites : none
'-- Invoked       : mxMapsLocalizer>LoadMapTranslations
'-- Args          : oOwnerWorkbook  - the workbook of the translated object : the matrix is looked for there only
'                   sMatrixCodeName - codename of the matrix sheet, unique within that workbook
'                   sTargetLang     - the language code
'-- Returns       : a 1-based array key | text type | text (peFCT_TRNSMX_COLINDXS), for the rows whose cell in that
'                   language is filled ; Empty when the sheet or the language is missing
'----------------------------------------------------------
Public Function MatrixEntries(ByRef oOwnerWorkbook As Workbook, ByVal sMatrixCodeName As String, _
                             ByVal sTargetLang As String) As Variant
    
    On Error GoTo ErrH:

Dim ws            As Worksheet
Dim cTmp          As Collection
Dim avI18n        As Variant, av() As Variant
Dim vEntry        As Variant
Dim sHeaderWanted As String
Dim i             As Long, lCol As Long
    
    If oOwnerWorkbook Is Nothing Then Exit Function
    Set ws = ThisWorkbook.Maps.MapsSheets.SetSheetByCodeName(oOwnerWorkbook, sMatrixCodeName)
    If ws Is Nothing Then Exit Function
    
    avI18n = ws.UsedRange.Value
    '-- The source's own language is served by the native column, whose header is csSOURCELANG and
    '   never an LCID : the caller asks for it by the reserved code, not by the header's wording
    sHeaderWanted = sTargetLang
    If sTargetLang = ThisWorkbook.Maps.MapsLocalizer.SourceLanguageCode Then sHeaderWanted = csSOURCELANG
    '-- Case- and blank-tolerant. A wording error still fails.
    For i = ceRNG_TRNSMX_COL_FIRSTLANG To UBound(avI18n, 2)
        If StrComp(Trim$(CStr(avI18n(ceRNG_TRNSMX_ROW_HEADER, i))), sHeaderWanted, vbTextCompare) = 0 Then
            lCol = i: Exit For
        End If
    Next i
    If lCol = 0 Then Exit Function
    
    Set cTmp = New Collection
    For i = ceRNG_TRNSMX_ROW_FIRSTDATA To UBound(avI18n, 1)
        If Len(CStr(avI18n(i, lCol))) > 0 Then _
            cTmp.Add Array(CStr(avI18n(i, ceRNG_TRNSMX_COL_KEY)), CStr(avI18n(i, ceRNG_TRNSMX_COL_TEXTTYPE)), avI18n(i, lCol))
    Next i
    If cTmp.Count = 0 Then Exit Function
    ReDim av(1 To cTmp.Count, 1 To peFCT_TRNSMX_COLINDX_TEXT)
    i = 0
    For Each vEntry In cTmp
        i = i + 1
        av(i, peFCT_TRNSMX_COLINDX_KEY) = vEntry(0)
        av(i, peFCT_TRNSMX_COLINDX_KIND) = vEntry(1)
        av(i, peFCT_TRNSMX_COLINDX_TEXT) = vEntry(2)
    Next vEntry
    
    MatrixEntries = av
    
    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsTranslationAuthoring.MatrixEntries", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : True if the user may write to this sheet's library
'-- Prerequisites : none
'-- Invoked       : Me>CreateTranslationMatrix, >EditTranslationMatrix,
'                   >GetEditableTranslationMatrices, >GetOwnersWithoutTranslationMatrix
'-- Args          : oSheet - a matrix, a source or a groups list
'-- Returns       : True when it lives in the user library, or when running the dev build
'-- N.B           : the product library is read-only for a user by design : it is replaced at
'                   every version. To alter a product source, derive it into the user library
'                   first - the edit flow does that on its own
'----------------------------------------------------------
Private Function IsUserEditable(ByRef oSheet As Worksheet) As Boolean

    On Error GoTo ErrH:

    If oSheet Is Nothing Then Exit Function
    If ThisWorkbook.IsDevBuild Then IsUserEditable = True: Exit Function
    IsUserEditable = (ThisWorkbook.Maps.MapsLibraries.LibraryOf(oSheet) = peOBJ_MXTPES_LIBROLE_USER)

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsTranslationAuthoring.IsUserEditable", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Wrapper for ThisWorkbook.Maps.MapsLocalizer.GetText function
'-- Prerequisites : None
'-- Invoked       : Me>ControlTranslationMatrix, >CreateTranslationMatrix,
'                   >GuardTranslationMatrixOnClose, >ImportTranslationMatrixToAddIn
'-- Args          : text ID
'-- Returns       : localized text
'----------------------------------------------------------

Private Function GetText(ByVal sText As String) As String
    
    GetText = ThisWorkbook.Maps.MapsLocalizer.GetText(sText)
    
End Function


