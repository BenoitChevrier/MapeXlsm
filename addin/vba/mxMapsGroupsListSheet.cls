VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "mxMapsGroupsListSheet"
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
' Class name    : mxMapsGroupsListSheet
' Hierarchy     : ThisWorkbook > mxMaps > mxMapsGroupsListSheet
' Purpose       : Embeds the properties and methods of the groups list sheets (Grps) :
'                 groups reading, companion GrpT resolution, i18n matrix material
' Depends on    : mxMaps, mxMapsSheets, mxMapsLocalizer, mxMap, mxMapIDsHandler,
'                 gpcDictionary, fmodArraysFunctions, fmodRangesFunctions
'
'------------------------------------------------------------------------------


'--------------------------------------
' Enumerations
'--------------------------------------
' Private Enum ceRNG_GLISTS_COL                                                         : sheet columns enumeration
' Private Enum ceRNG_GLISTS_ROW                                                         : sheet rows enumeration
' Private Enum ceRNG_GRPDEF_ROW                                                               : control engine, a group definition row
' Private Enum ceRNG_GRMMBR_ROW                                                              : control engine, a membership row
' Public  Enum peFCT_GLISTS_COLINDXS                                                    : groups lists columns indexes
' Public  Enum peFCT_GLISTS_MODES                                                       : how a groups list reads : independent tags, or one partition
'--------------------------------------

'--------------------------------------
' Methods
'--------------------------------------
' Public  GetAvailableGroupsLists       () As Variant                                   : (localized title, codename) of every list
' Public  GetSectorsByGroupList         (ByVal sGrpsLstSheetCodeName As String) _
'                                                                           As Variant  : sectors-by-group block as a 2D array
' Public  GroupColumnHeader             () As String                                    : reserved header of the group column of a flat list
' Public  GetGroupsList                 (ByVal sGrpsLstSheetCodeName As String) _
'                                                                           As Variant  : whole groups block, sorted
' Public  GroupsListMode                (ByVal sGrpsListCodeName As String) _
'                                                          As peFCT_GLISTS_MODES        : declared reading mode ; fail-loud, no default
' Public  GroupsListTranslationSheetCodeName _
'                                       (ByVal sGrpsListCodeName As String) As String   : companion GrpT codename (tolerant)
' Public  GroupsListTranslationWorkbook _
'                                       (ByVal sGrpsListCodeName As String) As Workbook : the list's workbook, where its GrpT is looked for
' Public  SetGroupsListTranslationSheetCodeName _
'                                       (ByVal sGrpsListCodeName As String, _
'                                        ByVal sCode As String)                         : stamps the companion GrpT codename
' Public  Get18nMatrixSheetArray        (ByVal sGrpsListCodeName As String) As Variant  : i18n matrix rows (title + labels)
' Public  GroupsListLanguage            (ByVal sGrpsListCodeName As String) As String   : default language of the group labels
' Public  GroupsListTitle               (ByVal sGrpsListCodeName As String) As String   : native grouping title
' Public  GroupsListCodeSpaces          (ByVal sGrpsListCodeName As String) As String   : raw code space -> key column declaration
' Public  GroupsListMaxGroupIDLength    (ByVal sGrpsListCodeName As String) As Long     : longest GroupID of the list, in characters
' Public  GroupsListKeyColumnHeader     (ByVal sGrpsListCodeName As String, _
'                                        ByVal sCodeSpace As String) As String          : key column carrying a given code space
'
' === Authoring ===
' Public  CreateGroupsMatrixSheet       (ByVal sSourceKey As String, ByVal iLvl As Integer, _
'                                        ByVal sMode As String, ByVal sTitle As String, _
'                                        ByVal sLang As String, _
'                                        Optional ByVal sGrpCodeSpace As String) As String : creates the flat table, pre-filled with the source's sectors
' Private GroupIDHeader                 (ByVal lMapWidth As Long, _
'                                        ByVal sGrpCodeSpace As String) As String       : the group-code column header : what to type, its length
' Private CharactersWord                (ByVal lCount As Long) As String                : "character" or "characters" after a count
' Private TaxonomyNodeHeader            (ByVal sGrpNode As String, _
'                                        ByVal sGrpCodeSpace As String) As String       : the taxonomy-node column header : pre-filled, or free
' Public  ControlGroupsMatrix           (Optional ByVal sGMtxCodeName As String, _
'                                        Optional ByVal bSilent As Boolean) As Boolean  : checks a filled matrix, per its declared mode
' Private CheckGroupsRows               (ByVal cDefs As Collection, ByVal cMembs, ... ) : the rules a matrix and a list share
' Public  ControlGroupsList             (Optional ByVal sListCodeName As String, _
'                                        Optional ByVal bSilent As Boolean) As Boolean  : checks a list's working copy
' Private ReadGroupsListRows            (ByRef oSheet As Worksheet, ByRef cDefs, ... )  : a list sheet into the engine's rows, its structure faults
' Private GroupsBlockLastRow            (ByRef oSheet As Worksheet) As Long             : last row of a list's groups block
' Private AppendNote                    (ByRef sNotes As String, ByRef lNotes As Long, _
'                                        ByVal sNote As String)                         : counts a note, writes it under the cap
' Private StartGroupsListModification   (ByVal sListCodeName As String)                 : a list's working copy in the active workbook
' Private PendingGroupsListCopy         () As Worksheet                                 : the list working copy in progress, or Nothing
' Public  SaveGroupsListCopy            ()                                              : the working copy over its original, or as a new list
' Private AbandonGroupsListSave         (ByRef oCopy As Worksheet)                      : a save called off : offers to delete the copy
' Public  ListSheetTranslationCodeName  (ByRef oSheet As Worksheet) As String           : a list sheet's GrpT pointer, read on the sheet
' Public  SetListSheetTranslationCodeName (ByRef oSheet As Worksheet, _
'                                        ByVal sCode As String)                         : stamps it on the sheet
' Private AppendCodeListVerdict         (ByVal sCodeSpace As String, ByVal sCode As String, _
'                                        ByVal bGroup As Boolean, ByRef sFaults As String, _
'                                        ByRef lFaults As Long, ByRef sNotes As String, _
'                                        ByRef lNotes As Long)                          : a code against the list of its space : fault or note
' Private AppendFault                   (ByRef sFaults As String, ByRef lFaults As Long, _
'                                        ByVal sFault As String)                        : counts a fault, writes it under the cap
' Private FileNodelessGroups            (ByRef oSheet As Worksheet, ByRef avTable, _
'                                        ByVal dctNodeless As gpcDictionary, _
'                                        ByVal sNode As String)                         : files the groups with no node under a node
' Public  IsCheckedGroupsSheet          (ByVal oSheet As Object) As Boolean             : the matrix or list copy that last passed an explicit control
' Private CheckedSheetKey               (ByRef oSheet As Worksheet) As String           : workbook|codename, the key of that mark
' Private SectorsOfCodeSpaceLevel1      (ByVal sCodeSpace As String) As gpcDictionary   : the level-1 sectors of the source declaring a code space
' Private GetText                       (ByVal sText As String)                         : localized text for a string ID (MapsLocalizer wrapper)
' Public  GenerateGroupsListFromMatrix  (Optional ByVal sGMtxCodeName As String) _
'                                                                             As String : turns the matrix into a list, registered in the user library, then deletes the matrix
' Public  PendingGroupsMatrix           () As Worksheet                                 : the groups matrix in progress in any open workbook, or Nothing
' Private WriteSheetLabels              (ByRef oSheet As Worksheet, ByVal lRow As Long, _
'                                        ByVal lCol As Long, ByVal bAcross As Boolean, _
'                                        ByVal vKeys As Variant)                        : localized texts into a header row or a label column
' Private GMtxMeta                      (ByRef oSheet As Worksheet, _
'                                                  ByVal iMetaRow As Integer) As String : one metadata value of a matrix sheet
' Public  GroupsListGroupsCodeSpace     (ByVal sGrpsListCodeName As String) As String   : the code space of a list's group IDs ('' if none)
' Private SourceOfMatrix                (ByRef oSheet As Worksheet) As mxMapSourceSheet : the source a matrix was built against
'--------------------------------------

Option Explicit

'----- Class variables
Private csCheckedGroupsMatrixKey            As String       'workbook|codename of the matrix that last passed an explicit control
Private csCheckedGroupsListKey              As String       'workbook|codename of the list working copy that last passed an explicit control
Private csBeingModifiedGroupsListKey        As String       'full key (MakeMapSourceKey) of the list the working copy was taken from (workflow 5.3)

'----- Class constants
Private Const csI18N_KEY_GROUPSLISTTITLE    As String = "TITLE"

'- Reading mode, one of the list's metadata. Language-invariant tokens, like a code space : never localized
Private Const csMODE_TAGS                   As String = "TAGS"
Private Const csMODE_PARTITION              As String = "PARTITION"

'-- Groups matrix sheet (GMtx) : the flat table the user fills. Twin of the template's layout
Private Const ciRNG_GMTX_ROW_FIRSTDATA      As Integer = 2
Private Const ciRNG_GMTX_COL_SOURCEID       As Integer = 1
Private Const ciRNG_GMTX_COL_SCTLABEL       As Integer = 2
Private Const ciRNG_GMTX_COL_GRPID          As Integer = 3
Private Const ciRNG_GMTX_COL_GRPLONGLABEL   As Integer = 4
Private Const ciRNG_GMTX_COL_GRPSHORTLABEL  As Integer = 5
Private Const ciRNG_GMTX_COL_GRPTAXONOMYID  As Integer = 6   'col F : taxonomy node of the group, optional
Private Const ciRNG_GMTX_COL_META_LABEL     As Integer = 8   'col H : the metadata labels, written in the interface language

Private Const ciRNG_GMTX_ROW_HEADER         As Integer = 1   'header row of both blocks : the table's columns, the metadata block's label | value
Private Const ciRNG_GMTX_ROW_META_INIT      As Integer = 2   'first metadata row, under the block's own header row
Private Const ciRNG_GMTX_COL_META_VALUE     As Integer = 9

'-- Rows of the GMtx metadata block, in the order the guided form writes them
Private Const ciRNG_GMTX_META_SOURCEKEY     As Integer = 1
Private Const ciRNG_GMTX_META_LEVEL         As Integer = 2
Private Const ciRNG_GMTX_META_CODESPACE     As Integer = 3
Private Const ciRNG_GMTX_META_MODE          As Integer = 4
Private Const ciRNG_GMTX_META_TITLE         As Integer = 5
Private Const ciRNG_GMTX_META_LANGUAGE      As Integer = 6
'-- optional : the code space of the group IDs. Empty is legitimate : the groups may be coded E0001...,
'   like a list of French EPCI (intermunicipal bodies) numbered by hand, which belongs to no code space.
'   A list whose groups are a code space can serve as a level over the map source that declares it
Private Const ciRNG_GMTX_META_GRPCODESPACE  As Integer = 7
Private Const clMAX_MATRIX_NOTES            As Long = 20    'retired-code notes written in the control MsgBox

'-- Fixed geometry of the matrix block, counted from ceRNG_GLISTS_COL_SCTLISTS_INIT (see below)
Private Const ciGLISTS_KEYCOLS_COUNT        As Integer = 5   'cols J..N
Private Const ciGLISTS_LABELCOLS_COUNT      As Integer = 2   'cols O..P, free. Only used for human reading

'- Default prefix of the first key column of a generated list. A named default, not a literal :
'  the author may rename it, provided the "Code spaces" declaration follows
Private Const csGLISTS_DEFAULTKEYHEADER     As String = "KEY"

'- Reserved header of the single group column of a flat list. It tells the two storage forms apart : in the
'  cross-tab form a group column's header is the group's own token, and no token may be this one
'  (Me>CheckGroupsRows refuses it as a GroupID)
Private Const csGLISTS_GROUPCOLHEADER       As String = "GroupID1"

Private Const clMAX_MATRIX_FAULTS           As Long = 25    'faults written in the control MsgBox, the rest counted

'----- Class enumerations

'-- Groups-list sheet layout. Three blocks side by side, one blank column between each, all sharing row 1 as their header row :
'     A/B  metadata : labels in A (human reading only), values in B
'     D-H  groups   : ParentedID (matrix header token) | SourceID (the GroupID key) | short | long label | taxonomy node
'     J-   matrix   : 5 key columns, then 2 free label columns, then the group columns
'   The frame is fixed : the group columns always start at the same offset, whatever the number
'   of key columns actually filled
Private Enum ceRNG_GLISTS_COL
    ceRNG_GLISTS_COL_META_LABEL = 1         'col A : metadata labels - decorative, never read
    ceRNG_GLISTS_COL_META = 2               'col B : metadata values
    ceRNG_GLISTS_COL_GRPDEF_PARENTEDID = 4  'col D : groups block, first column
    ceRNG_GLISTS_COL_GRPDEF_SOURCEID = 5    'col E : GroupID key
    ceRNG_GLISTS_COL_GRPDEF_SHORTLABEL = 6  'col F : native short label
    ceRNG_GLISTS_COL_GRPDEF_LONGLABEL = 7   'col G : native long label
    ceRNG_GLISTS_COL_GRPDEF_TAXONOMYID = 8  'col H : taxonomy node of the group, optional
    ceRNG_GLISTS_COL_SCTLISTS_INIT = 10     'col J : matrix, first key column
End Enum

'-- All rows of a GrpsLists sheet.
Private Enum ceRNG_GLISTS_ROW
    ceRNG_GLISTS_ROW_LISTS_HEADER = 1       'every block : header row
    ceRNG_GLISTS_ROW_LISTS_FIRSTDATA = 2    'every block : first data row
    ceRNG_GLISTS_ROW_META_TITLE = 2         'col B : grouping title
    ceRNG_GLISTS_ROW_META_LANGUAGE = 3      'col B : default language of the group labels
    ceRNG_GLISTS_ROW_META_TRANSCODE = 4     'col B : companion GrpT codename
    ceRNG_GLISTS_ROW_META_CODESPACES = 5    'col B : <column header>=<code space> pairs
    ceRNG_GLISTS_ROW_META_MODE = 6          'col B : reading mode (TAGS / PARTITION), mandatory
End Enum

'-- The normalized rows of the control engine (Me>CheckGroupsRows) : one per group definition, one per
'   membership, whatever the sheet they were read from - a matrix row is both, a list keeps them apart
Private Enum ceRNG_GRPDEF_ROW
    ceRNG_GRPDEF_ROW_ROW = 0                      'sheet row, for the messages
    ceRNG_GRPDEF_ROW_GROUP                        'GroupID
    ceRNG_GRPDEF_ROW_LONG                         'long label
    ceRNG_GRPDEF_ROW_SHORT                        'short label
    ceRNG_GRPDEF_ROW_NODE                         'taxonomy node, optional
End Enum
Private Enum ceRNG_GRMMBR_ROW
    ceRNG_GRMMBR_ROW_ROW = 0                     'sheet row, for the messages
    ceRNG_GRMMBR_ROW_SECTOR                      'the sector's key
    ceRNG_GRMMBR_ROW_GROUP                       'the GroupID it belongs to
End Enum

'----------------------------------------------------------
' Public enumerations
'----------------------------------------------------------

'-- Array indexes of the block GetGroupsList returns, never sheet columns : the block starts on column D, so
'   index 1 is column D
Public Enum peFCT_GLISTS_COLINDXS
    peFCT_GLISTS_COLINDX_PARENTEDID = 1    'col D : membership-matrix header token (native, language-invariant)
    peFCT_GLISTS_COLINDX_SOURCEID          'col E : GroupID key
    peFCT_GLISTS_COLINDX_SHORTLABEL        'col F : native short label
    peFCT_GLISTS_COLINDX_LONGLABEL         'col G : native long label
    peFCT_GLISTS_COLINDX_TAXONOMYID        'col H : taxonomy node of the group, optional ; "" = the group is simply never offered under a node
End Enum

'-- How the membership matrix is read. TAGS : the groups are independent - a country is in the G20 and in
'   NATO -, one is selected and the rest of the map is out-of-group. PARTITION : the groups divide the map,
'   a sector belongs to exactly one. Declared per list, with no default : a wrong guess silently changes
'   what a map means. 1-based, so that 0 is never a valid mode
Public Enum peFCT_GLISTS_MODES
    peFCT_GLISTS_MODE_TAGS = 1
    peFCT_GLISTS_MODE_PARTITION
End Enum


'----------------------------------------------------------
' Methods
'----------------------------------------------------------

'----------------------------------------------------------
'-- Purpose       : Builds the (localized title, codename) array of every groups list sheet
'                   of the add-in, sorted by title - feeds the groups list combo
'-- Prerequisites : Me>Parent (the mxMaps graph) is initialized
'-- Invoked       : mxMapsTaxonomyCoverage>BuildSourcesGroups ; ufMapChoice>FillGroupsListsCombo ;
'                   ufMapeXlsmObjects>UserForm_Activate
'-- Args          : none
'-- Returns       : 2D Variant array : (n, 0) = localized title, (n, 1) = sheet codename
'----------------------------------------------------------
Public Function GetAvailableGroupsLists() As Variant

    On Error GoTo ErrH:

Dim oSheet                      As Worksheet
Dim avGroupsListsSheetName()
Dim n                           As Long
Const iGROUPSLISTLABEL          As Integer = 0
Const iGROUPSLISTSHEETCODENAME  As Integer = 1

    With ThisWorkbook.Maps.MapsLocalizer
    ReDim avGroupsListsSheetName(0 To 0, iGROUPSLISTLABEL To iGROUPSLISTSHEETCODENAME)
    n = 0
    For Each oSheet In ThisWorkbook.Maps.MapsLibraries.SheetsOfTypeAcrossLibraries(peOBJ_MTYPES_SHTTYPE_GROUPS)
        If n > 0 Then fmodArraysFunctions.Redim2DDim1 avGroupsListsSheetName, 1
        avGroupsListsSheetName(n, iGROUPSLISTLABEL) = _
            .GetLocalizedMapItemText( _
                oSheet.Parent, _
                Me.GroupsListTranslationSheetCodeName(oSheet.CodeName), _
                .Language, _
                csI18N_KEY_GROUPSLISTTITLE, peOBJ_MAPSRC_TXTTYPE_GROUPSLISTTITLE, _
                Me.GroupsListTitle(oSheet.CodeName))
        avGroupsListsSheetName(n, iGROUPSLISTSHEETCODENAME) = oSheet.CodeName
        n = n + 1
    Next
    End With
    
    avGroupsListsSheetName = fmodArraysFunctions.SortedRowsByTextColumn( _
            avGroupsListsSheetName, iGROUPSLISTLABEL)

    GetAvailableGroupsLists = avGroupsListsSheetName

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsGroupsListSheet.GetAvailableGroupsLists", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Reads the sectors-by-group lists block of a groups list sheet
'-- Prerequisites : the groups list sheet exists in the add-in
'-- Invoked       : mxMapSourceSheet>GetNewMapGroupsBySourceID, >GetNewMapGroupSectorCounts
'-- Args          : sGrpsLstSheetCodeName = the groups list sheet codename
'-- Returns       : 2D Variant array of the block values
'----------------------------------------------------------
Public Function GetSectorsByGroupList(ByVal sGrpsLstSheetCodeName As String) As Variant

    On Error GoTo ErrH:

Dim oGrpLstSheet As Worksheet
    
    Set oGrpLstSheet = ThisWorkbook.Maps.MapsLibraries.RequiredSheetByCodeName(sGrpsLstSheetCodeName)

    GetSectorsByGroupList = fmodRangesFunctions.GetBlockAsArray( _
            oGrpLstSheet, _
            ceRNG_GLISTS_ROW_LISTS_HEADER, ceRNG_GLISTS_COL_SCTLISTS_INIT, _
            0, oGrpLstSheet.UsedRange.Column + oGrpLstSheet.UsedRange.Columns.Count - 1)
            
    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsGroupsListSheet.GetSectorsByGroupList", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : The reserved header naming the group column of a flat (partition) list : the readers
'                   of mxMapSourceSheet recognise the form by it
'-- Prerequisites : none
'-- Invoked       : mxMapSourceSheet>GetNewMapGroupsBySourceID, >GetNewMapGroupSectorCounts
'-- Args          : none
'-- Returns       : the reserved header
'----------------------------------------------------------
Public Property Get GroupColumnHeader() As String
    GroupColumnHeader = csGLISTS_GROUPCOLHEADER
End Property

'----------------------------------------------------------
'-- Purpose       : Reads the whole groups block of a groups list sheet (from row 2), sorted
'-- Prerequisites : the groups list sheet exists in the add-in
'-- Invoked       : Me>Get18nMatrixSheetArray, >GroupsListMaxGroupIDLength ; mxMapSourceSheet (3
'                   procedures) ; mxMapsTaxonomyCoverage>BuildSourcesGroups ;
'                   mxSectorsGroups>InitDynamic ; ufMapChoice>FillGroupsCombo ;
'                   xdevProjectObjectsTests>xdevProbeGroupWidth
'-- Args          : sGrpsLstSheetCodeName = the groups list sheet codename
'-- Returns       : 2D Variant array, sorted on the first column
'----------------------------------------------------------
Public Function GetGroupsList(ByVal sGrpsLstSheetCodeName As String) As Variant

    On Error GoTo ErrH:

Dim oGrpLstSheet As Worksheet
    
    Set oGrpLstSheet = ThisWorkbook.Maps.MapsLibraries.RequiredSheetByCodeName(sGrpsLstSheetCodeName)

    GetGroupsList = fmodRangesFunctions.GetBlockAsArray( _
            oGrpLstSheet, _
                ceRNG_GLISTS_ROW_LISTS_FIRSTDATA, ceRNG_GLISTS_COL_GRPDEF_PARENTEDID, _
                0, ceRNG_GLISTS_COL_GRPDEF_TAXONOMYID)
                
    fmodArraysFunctions.SortWithColChoice _
                GetGroupsList, _
                LBound(GetGroupsList, 1), _
                UBound(GetGroupsList, 1), _
                peFCT_GLISTS_COLINDX_PARENTEDID

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsGroupsListSheet.GetGroupsList", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Declared reading mode of a groups list : independent TAGS, or one PARTITION
'-- Prerequisites : the list declares its mode in its metadata ; raises otherwise : guessing it would
'                   silently change what a map says
'-- Invoked       : mxMapSourceSheet>GetNewMapGroupsBySourceID, >IsPartitionGrouping
'-- Args          : sGrpsListCodeName = the groups list codename
'-- Returns       : peFCT_GLISTS_MODES
'----------------------------------------------------------
Public Function GroupsListMode(ByVal sGrpsListCodeName As String) As peFCT_GLISTS_MODES

    On Error GoTo ErrH:

Dim oSheet As Worksheet
Dim sMode  As String

    Set oSheet = ThisWorkbook.Maps.MapsLibraries.RequiredSheetByCodeName(sGrpsListCodeName)
    sMode = UCase$(Trim$(CStr(oSheet.Cells(ceRNG_GLISTS_ROW_META_MODE, ceRNG_GLISTS_COL_META).Value)))

    Select Case sMode
        Case csMODE_TAGS
            GroupsListMode = peFCT_GLISTS_MODE_TAGS
        Case csMODE_PARTITION
            GroupsListMode = peFCT_GLISTS_MODE_PARTITION
        Case Else
            Err.Raise peERR_ERRHDL_CODENBR_GROUPSLISTMODEMALFORMED, "mxMapsGroupsListSheet.GroupsListMode", _
                "Groups list '" & sGrpsListCodeName & "' declares no readable mode in B" & _
                ceRNG_GLISTS_ROW_META_MODE & " : found '" & sMode & "', expected '" & _
                csMODE_TAGS & "' or '" & csMODE_PARTITION & "'."
    End Select

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsGroupsListSheet.GroupsListMode", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Companion GrpT codename of a groups list sheet : reads the dedicated field, and
'                   only it - a GrpT of the same serial may belong to another list (serials are handed
'                   out by Excel at copy time)
'-- Prerequisites : none (tolerant : empty codename or missing sheet return an empty string)
'-- Invoked       : 8 procedures in 6 modules : mxMapsTranslationAuthoring (2), mxSectorsGroups (2),
'                   Me (1), mxMapSourceSheet (1), mxMapsTaxonomyCoverage (1), ufMapChoice (1)
'-- Args          : sGrpsListCodeName = the groups list sheet codename
'-- Returns       : the GrpT codename, or an empty string
'----------------------------------------------------------
Public Function GroupsListTranslationSheetCodeName(ByVal sGrpsListCodeName As String) As String

    On Error GoTo ErrH:

Dim oSheet As Worksheet

    '-- no groups list (none selected yet / not applicable) -> no translation sheet :
    '   empty result, downstream i18n resolution falls back to native labels
    If Len(sGrpsListCodeName) = 0 Then Exit Function

    Set oSheet = ThisWorkbook.Maps.MapsLibraries.SheetByCodeName(sGrpsListCodeName)
    If oSheet Is Nothing Then Exit Function

    GroupsListTranslationSheetCodeName = CStr(oSheet.Cells(ceRNG_GLISTS_ROW_META_TRANSCODE, ceRNG_GLISTS_COL_META).Value)

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsGroupsListSheet.GroupsListTranslationSheetCodeName", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : The workbook a groups list sits in : its translation matrix is looked for there, and only there
'-- Prerequisites : none (tolerant : Nothing when the list is not found)
'-- Invoked       : mxMapSourceSheet>GetNewMapSectorsGroupsArray ; mxMapsTaxonomyCoverage>BuildSourcesGroups ;
'                   mxSectorsGroup>GetLabel ; ufMapChoice>FillGroupsCombo
'-- Args          : sGrpsListCodeName - the groups list sheet codename
'-- Returns       : the workbook, or Nothing
'----------------------------------------------------------
Public Function GroupsListTranslationWorkbook(ByVal sGrpsListCodeName As String) As Workbook

    On Error GoTo ErrH:

Dim oSheet As Worksheet

    If Len(sGrpsListCodeName) = 0 Then Exit Function
    Set oSheet = ThisWorkbook.Maps.MapsLibraries.SheetByCodeName(sGrpsListCodeName)
    If Not oSheet Is Nothing Then Set GroupsListTranslationWorkbook = oSheet.Parent

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsGroupsListSheet.GroupsListTranslationWorkbook", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Stamps the companion GrpT codename in the groups list dedicated field
'-- Prerequisites : the groups list sheet exists in the add-in (fail-loud resolution)
'-- Invoked       : mxMapsTranslationAuthoring>CreateTranslationMatrix, >DiscardTranslationMatrix
'-- Args          : sGrpsListCodeName = groups list codename ; sCode = final GrpT codename
'----------------------------------------------------------
Public Sub SetGroupsListTranslationSheetCodeName(ByVal sGrpsListCodeName As String, ByVal sCode As String)
    
        On Error GoTo ErrH:
    
        ThisWorkbook.Maps.MapsLibraries.RequiredSheetByCodeName(sGrpsListCodeName) _
          .Cells(ceRNG_GLISTS_ROW_META_TRANSCODE, ceRNG_GLISTS_COL_META).Value = sCode
          
        Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsGroupsListSheet.SetGroupsListTranslationSheetCodeName", Err.Description, Erl
End Sub

'----------------------------------------------------------
'-- Purpose       : Builds the i18n matrix rows for a groups list : the list title row plus,
'                   per group, one short-label row and one long-label row
'-- Prerequisites : the groups list sheet exists in a library
'-- Invoked       : mxMapsTranslationAuthoring>CreateTranslationMatrix
'-- Args          : sGrpsListCodeName = the groups list sheet codename
'-- Returns       : 2D Variant array (1-based) : key / text type / native text ; Empty when no row
'----------------------------------------------------------
Public Function Get18nMatrixSheetArray(ByVal sGrpsListCodeName As String) As Variant

    On Error GoTo ErrH:

Dim oGrpLstSheet As Worksheet
Dim cRows        As Collection
Dim dctSeen      As gpcDictionary
Dim vRow         As Variant
Dim avOut()      As Variant
Dim avGroups     As Variant
Dim sKindShort   As String, sKindLong As String, sKindTitle As String
Dim sKey         As String
Dim i            As Long


    avGroups = Me.GetGroupsList(sGrpsListCodeName)
    With ThisWorkbook.Maps
    With .MapsLocalizer
    sKindShort = .GetMapSourceTextType(peOBJ_MAPSRC_TXTTYPE_SHORTGROUPLABEL)
    sKindLong = .GetMapSourceTextType(peOBJ_MAPSRC_TXTTYPE_LONGGROUPLABEL)
    sKindTitle = .GetMapSourceTextType(peOBJ_MAPSRC_TXTTYPE_GROUPSLISTTITLE)
    End With
    Set oGrpLstSheet = .MapsLibraries.RequiredSheetByCodeName(sGrpsListCodeName)
    End With

    Set cRows = New Collection
    Set dctSeen = New gpcDictionary
     cRows.Add Array(csI18N_KEY_GROUPSLISTTITLE, sKindTitle, oGrpLstSheet.Cells(ceRNG_GLISTS_ROW_META_TITLE, ceRNG_GLISTS_COL_META).Value)
    
    For i = LBound(avGroups, 1) To UBound(avGroups, 1)
            '-- The key is the group's raw SourceID (col E), never padded : a list serves sources
            '   whose group-ID width differs, so every reader unpads first (mxMapIDsHandler>UnpadGroupID).
            sKey = CStr(avGroups(i, peFCT_GLISTS_COLINDX_SOURCEID))
        If Len(sKey) > 0 And Not dctSeen.Exists(sKey) Then   'skips the rows with no GroupID, and duplicates
            dctSeen.Add sKey, True
             cRows.Add Array(sKey, sKindShort, avGroups(i, peFCT_GLISTS_COLINDX_SHORTLABEL))
             cRows.Add Array(sKey, sKindLong, avGroups(i, peFCT_GLISTS_COLINDX_LONGLABEL))
        End If
    Next i

    If cRows.Count = 0 Then Exit Function
    ReDim avOut(1 To cRows.Count, 1 To peFCT_TRNSMX_COLINDX_TEXT)
    i = 1
    For Each vRow In cRows
        avOut(i, peFCT_TRNSMX_COLINDX_KEY) = vRow(0): avOut(i, peFCT_TRNSMX_COLINDX_KIND) = vRow(1): avOut(i, peFCT_TRNSMX_COLINDX_TEXT) = vRow(2)
        i = i + 1
    Next vRow
    Get18nMatrixSheetArray = avOut

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsGroupsListSheet.Get18nMatrixSheetArray", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Default language of the group labels, read from its dedicated cell
'-- Prerequisites : the groups list sheet exists in a library (fail-loud resolution)
'-- Invoked       : mxMapsTranslationAuthoring>CreateTranslationMatrix
'-- Args          : sGrpsListCodeName = the groups list sheet codename
'-- Returns       : the language code string
'----------------------------------------------------------
Public Function GroupsListLanguage(ByVal sGrpsListCodeName As String) As String
    
    On Error GoTo ErrH:

    GroupsListLanguage = CStr( _
      ThisWorkbook.Maps.MapsLibraries.RequiredSheetByCodeName(sGrpsListCodeName).Cells(ceRNG_GLISTS_ROW_META_LANGUAGE, ceRNG_GLISTS_COL_META).Value)
    
    Exit Function

ErrH:

    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsGroupsListSheet.GroupsListLanguage", Err.Description, Erl
End Function

'----------------------------------------------------------
'-- Purpose       : Native grouping title, read from its dedicated cell
'-- Prerequisites : the groups list sheet exists in a library (fail-loud resolution)
'-- Invoked       : Me>GetAvailableGroupsLists ;
'                   mxMapsTranslationAuthoring>GetEditableTranslationMatrices,
'                   >GetOwnersWithoutTranslationMatrix ; ufMapChoice>PreArmGroupsFromCatalogue
'-- Args          : sGrpsListCodeName = the groups list sheet codename
'-- Returns       : the title text
'----------------------------------------------------------
Public Function GroupsListTitle(ByVal sGrpsListCodeName As String) As String
    
        On Error GoTo ErrH:
    
        GroupsListTitle = CStr( _
        ThisWorkbook.Maps.MapsLibraries.RequiredSheetByCodeName(sGrpsListCodeName).Cells(ceRNG_GLISTS_ROW_META_TITLE, ceRNG_GLISTS_COL_META).Value)
    
        Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsGroupsListSheet.GroupsListTitle", Err.Description, Erl
End Function

'----------------------------------------------------------
'-- Purpose       : Raw code-space declaration of a groups list : which code space each
'                   key column of the membership matrix carries.
'                   Format : "<column header>=<code space>" pairs, PROJECTFIELDSPLITTER between
'                   pairs - e.g. "ISO3=ISO-3166-1-A3|ISO2=ISO-3166-1-A2".
'                   Reads left-to-right like the sheet : the column, then what it holds
'-- Prerequisites : none (tolerant : empty codename or missing sheet return an empty string)
'-- Invoked       : Me>GroupsListGroupsCodeSpace, >GroupsListKeyColumnHeader
'-- Args          : sGrpsListCodeName = the groups list sheet codename
'-- Returns       : the raw declaration ; empty when the list declares nothing : such a list
'                   matches no source
'----------------------------------------------------------
Public Function GroupsListCodeSpaces(ByVal sGrpsListCodeName As String) As String

    On Error GoTo ErrH:

Dim oSheet As Worksheet

    If Len(sGrpsListCodeName) = 0 Then Exit Function

    Set oSheet = ThisWorkbook.Maps.MapsLibraries.SheetByCodeName(sGrpsListCodeName)
    If oSheet Is Nothing Then Exit Function

    GroupsListCodeSpaces = Trim$(CStr( _
        oSheet.Cells(ceRNG_GLISTS_ROW_META_CODESPACES, ceRNG_GLISTS_COL_META).Value))

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsGroupsListSheet.GroupsListCodeSpaces", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Header of the matrix key column carrying a given code space, i.e. the
'                   column whose values are matched against the map's SourceIDs.
'                   A list may declare several key columns (ISO2 and ISO3, NUTS0, ...) :
'                   that is what lets one list serve maps indexed differently
'-- Prerequisites : none (tolerant when the list declares nothing)
'-- Invoked       : mxMapSourceSheet>GetNewMapGroupsBySourceID, >GetNewMapGroupSectorCounts ;
'                   mxMapsTaxonomyCoverage>PairIsCompatible ; ufMapChoice>FillGroupsListsCombo ;
'                   xdevProjectObjectsTests>xdevProbeGroupWidth
'-- Args          : sGrpsListCodeName = the groups list codename
'                   sCodeSpace        = the code space to match
'-- Returns       : the column header, or empty when this list does not index that space - or
'                   when either side declares nothing, which every caller reads as incompatible
'-- N.B           : Undeclared and malformed are not the same thing - twin note in
'                   mxMapSourceSheet>GetSettingsCodeSpaceOfLevel
'----------------------------------------------------------
Public Function GroupsListKeyColumnHeader( _
    ByVal sGrpsListCodeName As String, _
    ByVal sCodeSpace As String) As String

    On Error GoTo ErrH:

Dim asPairs()   As String
Dim asPair()    As String
Dim sRaw        As String
Dim i           As Long

    If Len(Trim$(sCodeSpace)) = 0 Then Exit Function

    sRaw = Me.GroupsListCodeSpaces(sGrpsListCodeName)
    If Len(sRaw) = 0 Then Exit Function 'undeclared : no key column, the pair is incompatible

    asPairs = Split(sRaw, ThisWorkbook.PROJECTFIELDSPLITTER)
    For i = LBound(asPairs) To UBound(asPairs)
        If Len(Trim$(asPairs(i))) > 0 Then
            asPair = Split(asPairs(i), ThisWorkbook.PROJECTPAIRSPLITTER)
            If UBound(asPair) <> 1 Then _
                Err.Raise peERR_ERRHDL_CODENBR_CODESPACEMALFORMED, _
                    "mxMapsGroupsListSheet.GroupsListKeyColumnHeader", _
                    "Malformed code-space declaration in groups list '" & sGrpsListCodeName & _
                    "' : '" & asPairs(i) & "' (expected <column header>" & _
                    ThisWorkbook.PROJECTPAIRSPLITTER & "<code space>)."
            '-- Column on the left, code space on the right : reads like the
            '   sheet, and keeps the two natures apart - an internal column name against an
            '   external authority's contract. Two columns may name the same code space
            If UCase$(Trim$(asPair(1))) = UCase$(Trim$(sCodeSpace)) Then
                GroupsListKeyColumnHeader = Trim$(asPair(0))    'header, compared as authored
                Exit Function
            End If
        End If
    Next i

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsGroupsListSheet.GroupsListKeyColumnHeader", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Length of the longest GroupID of a list, i.e. the group-prefix width a map
'                   must offer for this list to be usable on it
'-- Prerequisites : none (tolerant : an unreadable list answers 0, which no map can fail)
'-- Invoked       : mxMapsTaxonomyCoverage>PairIsCompatible ; ufMapChoice>FillGroupsListsCombo
'-- Args          : sGrpsListCodeName = the groups list codename
'-- Returns       : the character count, 0 when the list holds no group
'-- N.B           : the constraint is on the GroupID (column E), never on the key column : the key is
'                   compared raw to raw SourceIDs, while the GroupID is padded to the map's prefix width -
'                   and PadGroupID leaves an over-long code untouched by contract
'----------------------------------------------------------
Public Function GroupsListMaxGroupIDLength(ByVal sGrpsListCodeName As String) As Long

    On Error GoTo ErrH:

Dim avGroups    As Variant
Dim lLen        As Long
Dim i           As Long

    If Len(sGrpsListCodeName) = 0 Then Exit Function

    avGroups = Me.GetGroupsList(sGrpsListCodeName)
    If fmodArraysFunctions.IsArrayEmpty(avGroups) Then Exit Function

    For i = LBound(avGroups, 1) To UBound(avGroups, 1)
        lLen = Len(Trim$(CStr(avGroups(i, peFCT_GLISTS_COLINDX_SOURCEID) & vbNullString)))
        If lLen > GroupsListMaxGroupIDLength Then GroupsListMaxGroupIDLength = lLen
    Next i

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsGroupsListSheet.GroupsListMaxGroupIDLength", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Groups lists authoring, from the ribbon : the objects form in groups mode, then the
'                   step it chose - a new groups matrix, a list copied for modification, a translation matrix
'                   created or opened
'-- Prerequisites : an active workbook (the ribbon callback checks it)
'-- Invoked       : mmodCustomRibbon>RCbHandleGroupsLists
'-- Args          : none
'-- N.B           : forms never open forms : each one is shown, returns, and the next is shown from here.
'                   A form opened from the QueryClose of another, inside its Unload, can end on Automation
'                   error 80010007. Twins : mxMaps>ProcessNewMap, >ProcessMapSources
'----------------------------------------------------------
Public Sub ProcessGroupsLists()

    On Error GoTo ErrH:

Dim ufObjects       As ufMapeXlsmObjects
Dim ufMatrix        As ufAddNewGroupsMatrix
Dim oPendingGMtx    As Worksheet
Dim eAction         As peFCT_MAPSHT_ACTTYPES
Dim sKey            As String

'---- 1. The objects form : what to do, and on what. It hides when the choice is made ; it is unloaded
'        here, before anything else is shown
    Set ufObjects = New ufMapeXlsmObjects
    ufObjects.AuthoringMode = peFCT_MAPSHT_ACTTYPE_GROUPSLISTSAUTHORING
    ufObjects.Show
    eAction = ufObjects.ChosenAction
    sKey = ufObjects.ChosenKey
    Unload ufObjects
    Set ufObjects = Nothing
    
    '---- Every step below leaves the current sheet : the windows open on it are closed first, with the
'     user's leave - the guard lets a switch by code through
    If eAction <> peFCT_MAPSHT_ACTTYPE_NONE Then
        If Not ThisWorkbook.Maps.CloseUFormsBeforeLeaving Then Exit Sub
    End If

'---- 2. The chosen step
    With ThisWorkbook.Maps

    Select Case eAction

        Case peFCT_MAPSHT_ACTTYPE_ADDGROUPSLIST
        '-- one matrix at a time : a matrix lives until its list is generated, then it is deleted, so
        '   one still open is in progress : it is named, and nothing else is started. It is not
        '   activated : it may sit in a library open hidden
            Set oPendingGMtx = Me.PendingGroupsMatrix
            If Not oPendingGMtx Is Nothing Then
                MsgBox GetText("MBX_USRWARNG_MSG_TEXT_GROUPSMATRIXPENDING") & vbCrLf & vbCrLf & _
                       oPendingGMtx.Parent.Name & " > " & oPendingGMtx.Name, vbExclamation, _
                       GetText("MBX_USRWARNG_MSG_TITL_GROUPSMATRIXPENDING")
            Else
            '-- the form runs first, deliberately : the mode it collects decides what the controls
            '   will demand. Its own button creates the sheet, and it unloads itself
                mmodCustomRibbon.DisplayMapeXlsmTab
                Set ufMatrix = New ufAddNewGroupsMatrix
                ufMatrix.Show
                Set ufMatrix = Nothing
                mmodCustomRibbon.DisplayMapeXlsmTab
            End If

        Case peFCT_MAPSHT_ACTTYPE_MODIFYGROUPSLIST
        '-- a working copy in the active workbook, never the list in its library :
        '   saved over its original, or as a new list (Me>SaveGroupsListCopy)
            StartGroupsListModification sKey

        Case peFCT_MAPSHT_ACTTYPE_EDITTRANSMATRIX
            .MapsTranslationAuthoring.EditTranslationMatrixByKey sKey

        Case peFCT_MAPSHT_ACTTYPE_ADDTRANSMATRIX
            .MapsTranslationAuthoring.CreateTranslationMatrix peOBJ_MTYPES_SHTTYPE_GROUPSTRANSLATION, sKey

        Case peFCT_MAPSHT_ACTTYPE_NONE
        '-- closed by the cross : nothing to do

        Case Else
            Err.Raise peERR_ERRHDL_CODENBR_UNEXPECTEDACTION, "mxMapsGroupsListSheet.ProcessGroupsLists", _
                "Action " & eAction & " is not a groups lists action."

    End Select

    End With

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsGroupsListSheet.ProcessGroupsLists", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Creates the groups matrix sheet from its template, stamps the metadata the
'                   guided form collected, and pre-fills the two key columns with the source's
'                   sectors at the chosen level
'-- Prerequisites : the GMtx template exists ; the source resolves
'-- Invoked       : ufAddNewGroupsMatrix>CmdBtn_CrtGMtx_Click
'-- Args          : sSourceCodeName - the source the sectors come from
'                   iLvl            - the level whose sectors are listed
'                   sMode           - TAGS or PARTITION, chosen before the typing starts so the
'                                     controls know what to demand
'                   sTitle          - the grouping's name
'                   sLang           - LCID of the labels the user will type
'                   sGrpCodeSpace   - the code space of the group ids, "" when they belong to none
'-- Returns       : the new sheet's codename
'-- N.B           : the user only fills columns C to F, the group code first ; columns A and B are written
'                   here, so that no sector code is typed by hand
'-- N.B           : every text of the sheet is written here in the interface language
'                   (Me>WriteSheetLabels), as the data sheet does : the template keeps only the
'                   formatting. Two headers are composed : the group code's (Me>GroupIDHeader) and the
'                   taxonomy node's (Me>TaxonomyNodeHeader). The metadata block has its own header row :
'                   label | value, the value header saying it is not to be edited
'-- N.B           : when the groups are a code space, their taxonomy node follows from it - the territory
'                   the space was found in (mxMapsCodeSpacesSheet>CodeSpaceTerritory) - and column F is
'                   pre-filled on every row with it : modifiable, never locked
'----------------------------------------------------------
Public Function CreateGroupsMatrixSheet( _
    ByVal sSourceKey As String, _
    ByVal iLvl As Integer, _
    ByVal sMode As String, _
    ByVal sTitle As String, _
    ByVal sLang As String, _
    Optional ByVal sGrpCodeSpace As String = vbNullString) As String

    On Error GoTo ErrH:

Dim oSheet      As Worksheet
Dim mxSrcSht    As mxMapSourceSheet
Dim avSectors   As Variant
Dim avMeta()    As Variant
Dim sUID As String, sFolder As String, sFile As String, sCode As String
Dim sGrpNode    As String

    '-- the full key, never the codename alone : two libraries may hold the same one, and
    '   re-resolving by codename answers the first every time (cf. GetAvailableMapSources)
    ThisWorkbook.Maps.MapsLibraries.GetMapSourceKeyComponents sSourceKey, sUID, sFolder, sFile, sCode
    Set mxSrcSht = New mxMapSourceSheet
    mxSrcSht.SetSourceSheetIdentity _
        ThisWorkbook.Maps.MapsLibraries.SheetByFullKey(sUID, sFolder, sFile, sCode)
    mxSrcSht.LoadMapSourceSettingsArray

    avSectors = mxSrcSht.GetSourceSectorsAtLevel(iLvl)
    If IsEmpty(avSectors) Then _
        Err.Raise peERR_ERRHDL_CODENBR_NODATATODISPLAY, "mxMapsGroupsListSheet.CreateGroupsMatrixSheet", _
            "The source holds no sector at level " & iLvl & "."

'---- The groups' taxonomy node, when their code space says it : the territory the space was found in
    If Len(sGrpCodeSpace) > 0 Then _
        sGrpNode = ThisWorkbook.Maps.MapsCodeSpacesSheet.CodeSpaceTerritory(mxSrcSht.GetSettingsMapTaxonomyID, sGrpCodeSpace)

    Set oSheet = ThisWorkbook.Maps.MapsSheets.SetNewSheet(ActiveWorkbook, , peOBJ_MTYPES_SHTTYPE_GROUPSMATRIX)
oSheet.Name = oSheet.CodeName
    CreateGroupsMatrixSheet = oSheet.CodeName
    csCheckedGroupsMatrixKey = vbNullString     'a new matrix is never checked - it may take a deleted one's codename

    Application.ScreenUpdating = False

'---- Metadata, in the order the template lays them out, under the block's header row
    ReDim avMeta(1 To 7, 1 To 1)
    avMeta(1, 1) = sSourceKey
    avMeta(2, 1) = iLvl
    avMeta(3, 1) = mxSrcSht.GetSettingsCodeSpaceOfLevel(iLvl)
    avMeta(4, 1) = sMode
    avMeta(5, 1) = sTitle
    avMeta(6, 1) = sLang
    avMeta(7, 1) = sGrpCodeSpace
    oSheet.Cells(ciRNG_GMTX_ROW_META_INIT, ciRNG_GMTX_COL_META_VALUE).Resize(7, 1).Value = avMeta

'---- The texts, in the interface language : the table's column headers - the group code's and the
'     taxonomy node's composed -, the metadata block's header row, then one label per value above, same order
    WriteSheetLabels oSheet, ciRNG_GMTX_ROW_HEADER, ciRNG_GMTX_COL_SOURCEID, True, Array( _
        "WKS_GRPMATRX_CLL_VLUE_HEADERSOURCEID", "WKS_GRPMATRX_CLL_VLUE_HEADERSECTORLABEL")
    oSheet.Cells(ciRNG_GMTX_ROW_HEADER, ciRNG_GMTX_COL_GRPID).Value = _
        GroupIDHeader(mxSrcSht.GetSettingsPaddedIDLength, sGrpCodeSpace)
    WriteSheetLabels oSheet, ciRNG_GMTX_ROW_HEADER, ciRNG_GMTX_COL_GRPLONGLABEL, True, Array( _
        "WKS_GRPMATRX_CLL_VLUE_HEADERGROUPLONGLABEL", "WKS_GRPMATRX_CLL_VLUE_HEADERGROUPSHORTLABEL")
    oSheet.Cells(ciRNG_GMTX_ROW_HEADER, ciRNG_GMTX_COL_GRPTAXONOMYID).Value = _
        TaxonomyNodeHeader(sGrpNode, sGrpCodeSpace)
WriteSheetLabels oSheet, ciRNG_GMTX_ROW_HEADER, ciRNG_GMTX_COL_META_LABEL, True, Array( _
        "WKS_GRPMATRX_CLL_VLUE_METAHEADERLABEL", "WKS_GRPMATRX_CLL_VLUE_METAHEADERVALUE")
    WriteSheetLabels oSheet, ciRNG_GMTX_ROW_META_INIT, ciRNG_GMTX_COL_META_LABEL, False, Array( _
        "WKS_GRPMATRX_CLL_VLUE_METASOURCE", "WKS_GRPMATRX_CLL_VLUE_METALEVEL", _
        "WKS_GRPMATRX_CLL_VLUE_METALEVELCODESPACE", "WKS_GRPMATRX_CLL_VLUE_METAMODE", _
        "WKS_GRPMATRX_CLL_VLUE_METATITLE", "WKS_GRPMATRX_CLL_VLUE_METALANGUAGE", _
        "WKS_GRPMATRX_CLL_VLUE_METAGROUPSCODESPACE")

'---- The keys : text format, or a numeric-looking code loses its leading zeros
    oSheet.Columns(ciRNG_GMTX_COL_SOURCEID).Resize(, ciRNG_GMTX_COL_GRPTAXONOMYID).NumberFormat = "@"
    oSheet.Cells(ciRNG_GMTX_ROW_FIRSTDATA, ciRNG_GMTX_COL_SOURCEID) _
          .Resize(UBound(avSectors, 1), 2).Value = avSectors

'---- The groups' node, on every row, when the space gives it
    If Len(sGrpNode) > 0 Then _
        oSheet.Cells(ciRNG_GMTX_ROW_FIRSTDATA, ciRNG_GMTX_COL_GRPTAXONOMYID) _
              .Resize(UBound(avSectors, 1), 1).Value = sGrpNode

    oSheet.Cells(ciRNG_GMTX_ROW_FIRSTDATA, ciRNG_GMTX_COL_GRPID).Activate
Application.ScreenUpdating = True

    Exit Function

ErrH:
    Application.ScreenUpdating = True
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsGroupsListSheet.CreateGroupsMatrixSheet", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : The header of the group-code column : what to type - a free code, or a code of
'                   the groups' code space - and, on a line of its own, its length
'-- Prerequisites : none
'-- Invoked       : Me>CreateGroupsMatrixSheet
'-- Args          : lMapWidth     - the source's ID width (its stamped padded length) ; 0 = unknown
'                   sGrpCodeSpace - the groups' code space, "" when none
'-- Returns       : the header text, one rule per line
'-- N.B           : it says the rule, never its reason. Free codes : one length for all the groups, at
'                   most the map's width - a list is offered on a map only when its longest group ID fits
'                   the map's ID width (mxMapsTaxonomyCoverage>PairIsCompatible). Codes of a space : the
'                   space's own rule - its lengths, capped by the map's width ; a space mixing lengths
'                   (French departments : 2 or 3) could not have a single one
'-- N.B           : a typed space the reference data lack gets no length line : the matrix control
'                   refuses it (CodeSpaceExists), and its lengths are not known
'----------------------------------------------------------
Private Function GroupIDHeader(ByVal lMapWidth As Long, ByVal sGrpCodeSpace As String) As String

    On Error GoTo ErrH:

Dim sText   As String
Dim lMin    As Long, lMax As Long

'---- What to type : a free code, or a code of the groups' space
    sText = "[" & GetText("WKS_GRPMATRX_CLL_VLUE_HEADERGROUPIDRULE") & " "
    If Len(sGrpCodeSpace) = 0 Then
        sText = sText & GetText("WKS_GRPMATRX_CLL_VLUE_HEADERGROUPIDFREE") & "]"

    '-- one length for all the groups, at most the map's width
        sText = sText & vbLf & "[" & GetText("WKS_GRPMATRX_CLL_VLUE_HEADERGROUPIDLENGTH") & " " & _
                GetText("WKS_GRPMATRX_CLL_VLUE_HEADERGROUPIDSAMEFORALL")
        If lMapWidth > 0 Then _
            sText = sText & ", " & GetText("WKS_GRPMATRX_CLL_VLUE_HEADERGROUPIDATMOST") & " " & lMapWidth & " " & _
                    CharactersWord(lMapWidth)
        sText = sText & "]"
    Else
        sText = sText & GetText("WKS_GRPMATRX_CLL_VLUE_HEADERGROUPIDINSPACE") & " " & sGrpCodeSpace & "]"

    '-- the space's lengths, capped by the map's width. When even the shortest does not fit, the
    '   space's own lengths are shown, and the matrix control refuses
        With ThisWorkbook.Maps.MapsCodeSpacesSheet
            If .CodeSpaceExists(sGrpCodeSpace) Then
                lMin = .GetCodeLengthMin(sGrpCodeSpace)
                lMax = .GetCodeLengthMax(sGrpCodeSpace)
                If lMapWidth > 0 And lMapWidth < lMax And lMapWidth >= lMin Then lMax = lMapWidth
                sText = sText & vbLf & "[" & GetText("WKS_GRPMATRX_CLL_VLUE_HEADERGROUPIDLENGTH") & " " & lMin
                If lMax > lMin Then _
                    sText = sText & " " & GetText("WKS_GRPMATRX_CLL_VLUE_HEADERGROUPIDLENGTHTO") & " " & lMax
                sText = sText & " " & CharactersWord(lMax) & "]"
            End If
        End With
    End If

    GroupIDHeader = sText

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsGroupsListSheet.GroupIDHeader", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : "character" or "characters", after a count
'-- Prerequisites : none
'-- Invoked       : Me>GroupIDHeader
'-- Args          : lCount - the count before the word
'-- Returns       : the localized word
'----------------------------------------------------------
Private Function CharactersWord(ByVal lCount As Long) As String

    On Error GoTo ErrH:

    If lCount > 1 Then
        CharactersWord = GetText("WKS_GRPMATRX_CLL_VLUE_HEADERGROUPIDCHARS")
    Else
        CharactersWord = GetText("WKS_GRPMATRX_CLL_VLUE_HEADERGROUPIDCHAR")
    End If

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsGroupsListSheet.CharactersWord", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : The header of the taxonomy-node column : pre-filled from the groups' code space,
'                   or free - and then how to pick a node
'-- Prerequisites : none
'-- Invoked       : Me>CreateGroupsMatrixSheet
'-- Args          : sGrpNode      - the node pre-filled from the space ; "" when none
'                   sGrpCodeSpace - the groups' code space, "" when none
'-- Returns       : the header text, one rule per line
'-- N.B           : the free case names the ribbon button "Pick a node..." (Me>PickGroupsTaxonomyNode)
'----------------------------------------------------------
Private Function TaxonomyNodeHeader(ByVal sGrpNode As String, ByVal sGrpCodeSpace As String) As String

    On Error GoTo ErrH:

Dim sText As String

    sText = GetText("WKS_GRPMATRX_CLL_VLUE_HEADERTAXONOMYNODE") & vbLf & "["
    If Len(sGrpNode) > 0 Then
        sText = sText & GetText("WKS_GRPMATRX_CLL_VLUE_HEADERTAXONOMYNODEPREFILLED") & " " & sGrpCodeSpace & ", " & _
                GetText("WKS_GRPMATRX_CLL_VLUE_HEADERTAXONOMYNODEEDITABLE") & " " & _
                ThisWorkbook.Maps.MapsTaxonomySheet.GetNodeLabel(sGrpNode) & " (" & sGrpNode & ")]"
    Else
        sText = sText & GetText("WKS_GRPMATRX_CLL_VLUE_HEADERTAXONOMYNODEFREE") & "]"
    End If

    TaxonomyNodeHeader = sText

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsGroupsListSheet.TaxonomyNodeHeader", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Files the selected groups of a groups matrix, or of the working copy of a groups list,
'                   under a taxonomy node picked in a tree (ufTaxonomyNodePicker) - or clears their filing
'-- Prerequisites : the active sheet is a groups matrix or a groups list working copy
'-- Invoked       : mmodCustomRibbon>RCbPickGroupsTaxonomyNode
'-- Args          : none
'-- N.B           : the node goes on every row of the selected groups - the control demands one node per
'                   group : one cell of a group is enough to file it whole. In a matrix, a selected row
'                   with no group code gets the node on its own ; in a list, a row of the groups block
'                   without a group is left alone
'-- N.B           : the selection must touch the node column, data rows - F in a matrix, H in a list -;
'                   the node of its first cell is shown in the picker as the current one. The tree opens
'                   collapsed
'-- N.B           : the picker hides when the choice is made, and is unloaded here - the pattern of
'                   Me>ProcessGroupsLists
'----------------------------------------------------------
Public Sub PickGroupsTaxonomyNode()

    On Error GoTo ErrH:

Dim oSheet      As Worksheet
Dim rngNodes    As Range
Dim oCell       As Range
Dim ufPicker    As ufTaxonomyNodePicker
Dim dctGroups   As gpcDictionary
Dim dctRows     As gpcDictionary
Dim avTable     As Variant
Dim avNodes()   As Variant
Dim sGrp        As String, sNode As String, sSelectionKey As String
Dim bConfirmed  As Boolean, bList As Boolean
Dim lGrpCol     As Long, lNodeCol As Long, lNodeIdx As Long, lFirstRow As Long
Dim lRows       As Long, lCount As Long, i As Long

    If ActiveSheet Is Nothing Then Exit Sub
    With ThisWorkbook.Maps.MapsSheets
        If .IsAGroupsMatrixSheet(ActiveSheet.CodeName) Then
            lGrpCol = ciRNG_GMTX_COL_GRPID
            lNodeCol = ciRNG_GMTX_COL_GRPTAXONOMYID
            lFirstRow = ciRNG_GMTX_ROW_FIRSTDATA
            sSelectionKey = "MBX_USRWARNG_MSG_TEXT_GMTXPICKSELECTION"
        ElseIf .IsAGroupsListSheet(ActiveSheet.CodeName) Then
            If Not .IsAGroupsListWorkingCopy(ActiveSheet) Then Exit Sub
            bList = True
            lGrpCol = ceRNG_GLISTS_COL_GRPDEF_SOURCEID
            lNodeCol = ceRNG_GLISTS_COL_GRPDEF_TAXONOMYID
            lFirstRow = ceRNG_GLISTS_ROW_LISTS_FIRSTDATA
            sSelectionKey = "MBX_USRWARNG_MSG_TEXT_GLSTPICKSELECTION"
        Else
            Exit Sub
        End If
    End With
    Set oSheet = ActiveSheet
    lNodeIdx = lNodeCol - lGrpCol + 1

'---- The selected cells of the node column, data rows only - in a list, the groups block's
    If bList Then
        lRows = GroupsBlockLastRow(oSheet)
    Else
        lRows = oSheet.UsedRange.Row + oSheet.UsedRange.Rows.Count - 1
    End If
    If TypeName(Selection) = "Range" And lRows >= lFirstRow Then _
        Set rngNodes = Application.Intersect(Selection, _
            oSheet.Range(oSheet.Cells(lFirstRow, lNodeCol), oSheet.Cells(lRows, lNodeCol)))
    If rngNodes Is Nothing Then
        MsgBox GetText(sSelectionKey), vbExclamation
        Exit Sub
    End If

'---- The groups of those rows ; in a matrix, a row with no group code counts on its own. Read from the
'     group column to the node column : always two columns or more, so always an array
    avTable = oSheet.Range(oSheet.Cells(lFirstRow, lGrpCol), oSheet.Cells(lRows, lNodeCol)).Value
    Set dctGroups = New gpcDictionary
    Set dctRows = New gpcDictionary
    For Each oCell In rngNodes.Cells
        i = oCell.Row - lFirstRow + 1
        sGrp = Trim$(CStr(avTable(i, 1) & vbNullString))
        If Len(sGrp) > 0 Then
            dctGroups(sGrp) = vbNullString
        ElseIf Not bList Then
            dctRows(CStr(i)) = vbNullString
        End If
    Next oCell
    If dctGroups.Count + dctRows.Count = 0 Then
        MsgBox GetText(sSelectionKey), vbExclamation
        Exit Sub
    End If

'---- The picker : the current node is the first selected cell's
    Set ufPicker = New ufTaxonomyNodePicker
    ufPicker.InitialNode = CStr(rngNodes.Cells(1, 1).Value & vbNullString)
    ufPicker.Show
    bConfirmed = ufPicker.Confirmed
    sNode = ufPicker.ChosenNode
    Unload ufPicker
    Set ufPicker = Nothing
    If Not bConfirmed Then Exit Sub

'---- Every row of the selected groups, and the selected rows with no group ; one write
    lCount = UBound(avTable, 1) - LBound(avTable, 1) + 1
    ReDim avNodes(1 To lCount, 1 To 1)
    For i = 1 To lCount
        sGrp = Trim$(CStr(avTable(i, 1) & vbNullString))
        If (Len(sGrp) > 0 And dctGroups.Exists(sGrp)) Or dctRows.Exists(CStr(i)) Then
            avNodes(i, 1) = sNode
        Else
            avNodes(i, 1) = avTable(i, lNodeIdx)
        End If
    Next i
    oSheet.Cells(lFirstRow, lNodeCol).Resize(lCount, 1).Value = avNodes

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsGroupsListSheet.PickGroupsTaxonomyNode", Err.Description, Erl

End Sub


'----------------------------------------------------------
'-- Purpose       : The rules a groups matrix and a groups list share, run on normalized rows : the
'                   metadata, the group definitions, the memberships, the group codes as a set, the
'                   declared code spaces, their code lists, the map source of the groups' space
'-- Prerequisites : the rows were read by Me>ControlGroupsMatrix or Me>ReadGroupsListRows
'-- Invoked       : Me>ControlGroupsList, >ControlGroupsMatrix
'-- Args          : cDefs         - the group definitions, Array(row, group, long, short, node) (ceRNG_GRPDEF_ROW)
'                   cMembs        - the memberships, Array(row, sector, group) (ceRNG_GRMMBR_ROW)
'                   dctAllSectors - every sector met, assigned or not : judged against its code list
'                   bHasRows      - False : the table is empty, already reported - no "no group" fault
'                   sMode, sTitle, sLanguage - the metadata, as read
'                   sLvlSpace     - the code space of the sectors ; sLvlSpaceFaultKey - the template
'                                   reporting it unknown, which names it from the reader's side
'                   sGrpSpace     - the code space of the groups, "" for free codes
'                   dctKnown      - the sectors the source holds ; Nothing or empty : not checked
'                   lMapWidth     - the map's code width ; 0 : not checked
'                   sFaults, lFaults, sNotes, lNotes - appended to and counted (Me>AppendFault caps)
'                   dctGrpLbl, dctGrpNode - [out] group -> its label, group -> its node
'-- N.B           : a matrix row is a definition and a membership, a list keeps the two apart (its groups
'                   block, its membership matrix)
'-- N.B           : the group codes : in capitals, every one ; free codes all of one length ; none longer
'                   than the map's codes. The codes of a space follow the space's own rule - its lengths,
'                   its code list. A lower-case code is reported once, and not judged against the code
'                   list : it would be counted twice
'----------------------------------------------------------
Private Sub CheckGroupsRows( _
    ByVal cDefs As Collection, _
    ByVal cMembs As Collection, _
    ByVal dctAllSectors As gpcDictionary, _
    ByVal bHasRows As Boolean, _
    ByVal sMode As String, _
    ByVal sTitle As String, _
    ByVal sLanguage As String, _
    ByVal sLvlSpace As String, _
    ByVal sLvlSpaceFaultKey As String, _
    ByVal sGrpSpace As String, _
    ByVal dctKnown As gpcDictionary, _
    ByVal lMapWidth As Long, _
    ByRef sFaults As String, ByRef lFaults As Long, _
    ByRef sNotes As String, ByRef lNotes As Long, _
    ByRef dctGrpLbl As gpcDictionary, ByRef dctGrpNode As gpcDictionary)

    On Error GoTo ErrH:

Dim oLoc        As mxMapsLocalizer
Dim dctSeen     As gpcDictionary
Dim dctLower    As gpcDictionary
Dim dctLengths  As gpcDictionary
Dim dctParents  As gpcDictionary
Dim vRow        As Variant
Dim vGrp        As Variant
Dim vSct        As Variant
Dim sSct        As String, sGrp As String, sLbl As String, sNode As String
Dim sLengths    As String
Dim lRow        As Long
Dim i           As Long

    Set oLoc = ThisWorkbook.Maps.MapsLocalizer
    Set dctGrpLbl = New gpcDictionary
    Set dctGrpNode = New gpcDictionary
    Set dctLower = New gpcDictionary
    Set dctSeen = New gpcDictionary

'---- 1/ Metadata : written by a form, so a gap here means the sheet was tampered with
    If sMode <> csMODE_TAGS And sMode <> csMODE_PARTITION Then _
        AppendFault sFaults, lFaults, oLoc.GetTextWith("MBX_USRWARNG_MSG_TEXT_GMTXFAULTMODE", sMode)
    If Len(sTitle) = 0 Then AppendFault sFaults, lFaults, GetText("MBX_USRWARNG_MSG_TEXT_GMTXFAULTTITLE")
    If Len(sLanguage) = 0 Then AppendFault sFaults, lFaults, GetText("MBX_USRWARNG_MSG_TEXT_GMTXFAULTLANGUAGE")

'---- 2/ The group definitions
    For Each vRow In cDefs
        lRow = vRow(ceRNG_GRPDEF_ROW_ROW)
        sGrp = vRow(ceRNG_GRPDEF_ROW_GROUP)
        sLbl = vRow(ceRNG_GRPDEF_ROW_LONG)
        sNode = vRow(ceRNG_GRPDEF_ROW_NODE)
        If Len(sGrp) = 0 Then
            AppendFault sFaults, lFaults, oLoc.GetTextWith("MBX_USRWARNG_MSG_TEXT_GMTXFAULTNOGROUPID", lRow)
        ElseIf InStr(1, sGrp, "_") > 0 Then
            '-- twin of mxMapIDsHandler>IDsDefaultSeparator : a groups matrix is authored
            '   with no map in hand, so the character is spelled out here
            AppendFault sFaults, lFaults, oLoc.GetTextWith("MBX_USRWARNG_MSG_TEXT_GMTXFAULTUNDERSCORE", lRow, sGrp)
        ElseIf UCase$(sGrp) = UCase$(csGLISTS_GROUPCOLHEADER) Then
            '-- Reserved : a flat list names its group column with this very token, and a
            '   group answering to it would make the two storage forms indistinguishable
            AppendFault sFaults, lFaults, oLoc.GetTextWith("MBX_USRWARNG_MSG_TEXT_GMTXFAULTRESERVED", lRow, sGrp)
        ElseIf Len(sLbl) = 0 Then
            AppendFault sFaults, lFaults, oLoc.GetTextWith("MBX_USRWARNG_MSG_TEXT_GMTXFAULTNOLABEL", lRow)
        Else
            '-- a code not in capitals is reported once per group, at its first row
            If StrComp(sGrp, UCase$(sGrp), vbBinaryCompare) <> 0 Then
                If Not dctLower.Exists(sGrp) Then
                    dctLower.Add sGrp, lRow
                    AppendFault sFaults, lFaults, oLoc.GetTextWith("MBX_USRWARNG_MSG_TEXT_GMTXFAULTLOWERCASE", lRow, sGrp)
                End If
            End If
            '-- one ID, one label : two labels for one ID and the list would pick one
            If dctGrpLbl.Exists(sGrp) Then
                If dctGrpLbl(sGrp) <> sLbl Then _
                    AppendFault sFaults, lFaults, oLoc.GetTextWith("MBX_USRWARNG_MSG_TEXT_GMTXFAULTTWOLABELS", _
                                                                 lRow, sGrp, dctGrpLbl(sGrp))
            Else
                dctGrpLbl(sGrp) = sLbl
            End If
            '-- the taxonomy node is optional - a group without one is simply never offered
            '   under a node - but a node that is written must exist and must be the group's
            '   one and only, exactly like its label
            If Len(sNode) > 0 Then
                If Not ThisWorkbook.Maps.MapsTaxonomySheet.NodeExists(sNode) Then
                    AppendFault sFaults, lFaults, oLoc.GetTextWith("MBX_USRWARNG_MSG_TEXT_GMTXFAULTUNKNOWNNODE", lRow, sNode)
                ElseIf dctGrpNode.Exists(sGrp) Then
                    If dctGrpNode(sGrp) <> sNode Then _
                        AppendFault sFaults, lFaults, oLoc.GetTextWith("MBX_USRWARNG_MSG_TEXT_GMTXFAULTTWONODES", _
                                                                     lRow, sGrp, dctGrpNode(sGrp))
                Else
                    dctGrpNode(sGrp) = sNode
                End If
            End If
        End If
    Next vRow
    If bHasRows And dctGrpLbl.Count = 0 Then AppendFault sFaults, lFaults, GetText("MBX_USRWARNG_MSG_TEXT_GMTXFAULTNOGROUP")

'---- 3/ The memberships : the source's sectors, when known ; PARTITION assigns once ; TAGS repeat,
'     but never the same pair twice
    For Each vRow In cMembs
        lRow = vRow(ceRNG_GRMMBR_ROW_ROW)
        sSct = vRow(ceRNG_GRMMBR_ROW_SECTOR)
        sGrp = vRow(ceRNG_GRMMBR_ROW_GROUP)
        If Not dctKnown Is Nothing Then
            If dctKnown.Count > 0 Then
                If Not dctKnown.Exists(sSct) Then _
                    AppendFault sFaults, lFaults, oLoc.GetTextWith("MBX_USRWARNG_MSG_TEXT_GMTXFAULTUNKNOWNSECTOR", lRow, sSct)
            End If
        End If
        If sMode = csMODE_PARTITION Then
            If dctSeen.Exists(sSct) Then
                AppendFault sFaults, lFaults, oLoc.GetTextWith("MBX_USRWARNG_MSG_TEXT_GMTXFAULTPARTITIONTWICE", lRow, sSct)
            Else
                dctSeen(sSct) = vbNullString
            End If
        Else
            If dctSeen.Exists(sSct & "|" & sGrp) Then
                AppendFault sFaults, lFaults, oLoc.GetTextWith("MBX_USRWARNG_MSG_TEXT_GMTXFAULTPAIRTWICE", lRow, sSct, sGrp)
            Else
                dctSeen(sSct & "|" & sGrp) = vbNullString
            End If
        End If
    Next vRow

'---- 3b/ The group codes as a set : free codes all of one length ; no code longer
'     than the map's - a list is offered on a map only when its codes fit (PairIsCompatible)
    If Len(sGrpSpace) = 0 Then
        Set dctLengths = New gpcDictionary
        For Each vGrp In dctGrpLbl.Keys
            dctLengths(CStr(Len(CStr(vGrp)))) = vbNullString
        Next vGrp
        If dctLengths.Count > 1 Then
            For i = 1 To 99
                If dctLengths.Exists(CStr(i)) Then sLengths = sLengths & IIf(Len(sLengths) > 0, ", ", "") & i
            Next i
            AppendFault sFaults, lFaults, oLoc.GetTextWith("MBX_USRWARNG_MSG_TEXT_GMTXFAULTLENGTHS", sLengths)
        End If
    End If
    If lMapWidth > 0 Then
        For Each vGrp In dctGrpLbl.Keys
            If Len(CStr(vGrp)) > lMapWidth Then _
                AppendFault sFaults, lFaults, oLoc.GetTextWith("MBX_USRWARNG_MSG_TEXT_GMTXFAULTTOOLONG", CStr(vGrp), lMapWidth)
        Next vGrp
    End If

'---- 4/ The declared code spaces against the reference data : a mistyped space pairs with nothing, and
'     nothing would say why. Every group ID must fit the lengths of the groups' space
    With ThisWorkbook.Maps.MapsCodeSpacesSheet
        If Len(sLvlSpace) > 0 Then
            If Not .CodeSpaceExists(sLvlSpace) Then _
                AppendFault sFaults, lFaults, oLoc.GetTextWith(sLvlSpaceFaultKey, sLvlSpace)
        End If
        If Len(sGrpSpace) > 0 Then
            If Not .CodeSpaceExists(sGrpSpace) Then
                AppendFault sFaults, lFaults, oLoc.GetTextWith("MBX_USRWARNG_MSG_TEXT_GMTXFAULTGROUPSSPACE", sGrpSpace)
            Else
                For Each vGrp In dctGrpLbl.Keys
                    If Len(CStr(vGrp)) < .GetCodeLengthMin(sGrpSpace) Or _
                       Len(CStr(vGrp)) > .GetCodeLengthMax(sGrpSpace) Then _
                        AppendFault sFaults, lFaults, oLoc.GetTextWith("MBX_USRWARNG_MSG_TEXT_GMTXFAULTSPACELENGTH", _
                            CStr(vGrp), sGrpSpace, .GetCodeLengthMin(sGrpSpace), .GetCodeLengthMax(sGrpSpace))
                Next vGrp
            End If
        End If
    End With

'---- 4b/ ... and the codes against the code lists of those spaces, when a space has one : a code
'     the list never held is a fault ; a retired code is only a note, reported without blocking. A
'     lower-case group code is not judged here : already reported
    If Len(sLvlSpace) > 0 And dctAllSectors.Count > 0 Then
        If ThisWorkbook.Maps.MapsCodeListsSheet.HasCodeList(sLvlSpace) Then
            For Each vSct In dctAllSectors.Keys
                AppendCodeListVerdict sLvlSpace, CStr(vSct), False, sFaults, lFaults, sNotes, lNotes
            Next vSct
        End If
    End If
    If Len(sGrpSpace) > 0 Then
        If ThisWorkbook.Maps.MapsCodeListsSheet.HasCodeList(sGrpSpace) Then
            For Each vGrp In dctGrpLbl.Keys
                If Not dctLower.Exists(CStr(vGrp)) Then _
                    AppendCodeListVerdict sGrpSpace, CStr(vGrp), True, sFaults, lFaults, sNotes, lNotes
            Next vGrp
        End If
    End If

'---- 5/ The groups against the map source that declares their code space, when one is named : a group
'     with no sector there is a parent that does not exist, and the list could not serve as a level.
'     Nothing is reported when no space is declared, nor when no map source carries it : the parent may
'     still have to be built
    If Len(sGrpSpace) > 0 And dctGrpLbl.Count > 0 Then
        Set dctParents = SectorsOfCodeSpaceLevel1(sGrpSpace)
        If Not dctParents Is Nothing Then
            For Each vGrp In dctGrpLbl.Keys
                If Not dctParents.Exists(UCase$(Trim$(CStr(vGrp)))) Then _
                    AppendFault sFaults, lFaults, oLoc.GetTextWith("MBX_USRWARNG_MSG_TEXT_GMTXFAULTNOTINFONDS", _
                                                                 CStr(vGrp), sGrpSpace)
            Next vGrp
        End If
    End If

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsGroupsListSheet.CheckGroupsRows", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Checks the working copy of a groups list before it is saved : the rules a matrix
'                   obeys (Me>CheckGroupsRows), plus the structure only a list has - its code-space
'                   declaration, its groups block, its membership matrix
'-- Prerequisites : the sheet is a groups list working copy (mxMapsSheets>IsAGroupsListWorkingCopy) in the
'                   active workbook
'-- Invoked       : Me>SaveGroupsListCopy ; mmodCustomRibbon>RCbControlGroupsList
'-- Args          : sListCodeName - the working copy ; empty = the active sheet
'                   bSilent       - True : no message, the "checked" mark untouched
'-- Returns       : True when the copy can be saved ; False too for any sheet that is not a working copy
'-- N.B           : a control reports, it does not raise : every fault here is the user's to fix
'-- N.B           : a list has no source : its sectors are judged against the code list of the first key
'                   column it declares - no sector set, no map width. Two notes, never blocking : a group
'                   with no sector, and a group the original list has and the copy lacks - the maps using
'                   it will not find it
'-- N.B           : an explicit control that passes marks the copy as checked - the only way to enable
'                   "Save to my library" (Me>IsCheckedGroupsSheet)
'----------------------------------------------------------
Public Function ControlGroupsList( _
    Optional ByVal sListCodeName As String = vbNullString, _
    Optional ByVal bSilent As Boolean = False) As Boolean

    On Error GoTo ErrH:

Dim oSheet      As Worksheet
Dim oOriginal   As Worksheet
Dim oCell       As Range
Dim oLoc        As mxMapsLocalizer
Dim cDefs       As Collection
Dim cMembs      As Collection
Dim dctAllSct   As gpcDictionary
Dim dctGrpLbl   As gpcDictionary
Dim dctGrpNode  As gpcDictionary
Dim dctMembGrps As gpcDictionary
Dim dctCopyGrps As gpcDictionary
Dim vRow        As Variant
Dim vGrp        As Variant
Dim sMode       As String, sTitle As String, sLanguage As String
Dim sLvlSpace   As String, sGrpSpace As String
Dim sFaults     As String, sNotes As String, sListNotes As String, sMessage As String
Dim lFaults     As Long, lNotes As Long, lListNotes As Long
Dim sUID        As String, sFolder As String, sFile As String, sCode As String
Dim sTransCode  As String
Dim lLastRow    As Long
Dim bMembsRead  As Boolean

    If Len(sListCodeName) = 0 Then
        If ActiveSheet Is Nothing Then Exit Function
        sListCodeName = ActiveSheet.CodeName
    End If
    If Not ThisWorkbook.Maps.MapsSheets.IsAGroupsListSheet(sListCodeName) Then Exit Function
    Set oSheet = ThisWorkbook.Maps.MapsSheets.SetRequiredSheetByCodeName(ActiveWorkbook, sListCodeName)
    If Not ThisWorkbook.Maps.MapsSheets.IsAGroupsListWorkingCopy(oSheet) Then Exit Function
    Set oLoc = ThisWorkbook.Maps.MapsLocalizer

'---- 1/ The sheet, read into the engine's rows ; the faults of its own structure come with it
    ReadGroupsListRows oSheet, cDefs, cMembs, dctAllSct, sMode, sTitle, sLanguage, _
      sLvlSpace, sGrpSpace, sFaults, lFaults, bMembsRead

'---- 2/ The rules a matrix and a list share. No source : no sector set, no map width
    CheckGroupsRows cDefs, cMembs, dctAllSct, True, sMode, sTitle, sLanguage, _
      sLvlSpace, "MBX_USRWARNG_MSG_TEXT_GLSTFAULTKEYSPACE", sGrpSpace, Nothing, 0, _
      sFaults, lFaults, sNotes, lNotes, dctGrpLbl, dctGrpNode

'---- 3/ Notes : the groups with no sector - only when the memberships could be read : a reading cut
'     short by a structure fault leaves every group sector-less, and the notes would all be false...
    Set dctMembGrps = New gpcDictionary
    For Each vRow In cMembs
        dctMembGrps(CStr(vRow(ceRNG_GRMMBR_ROW_GROUP))) = vbNullString
    Next vRow
    Set dctCopyGrps = New gpcDictionary
    For Each vRow In cDefs
        If Len(vRow(ceRNG_GRPDEF_ROW_GROUP)) > 0 Then
            dctCopyGrps(CStr(vRow(ceRNG_GRPDEF_ROW_GROUP))) = vbNullString
            If bMembsRead And Not dctMembGrps.Exists(CStr(vRow(ceRNG_GRPDEF_ROW_GROUP))) Then _
                AppendNote sListNotes, lListNotes, _
                    oLoc.GetTextWith("MBX_USRWARNG_MSG_TEXT_GLSTNOTEGROUPNOSECTOR", CStr(vRow(ceRNG_GRPDEF_ROW_GROUP)))
        End If
    Next vRow

'     ... and, when the original is known, the groups it had that the copy dropped, and a translation
'     pointer that names nothing in the original's library
    If Len(csBeingModifiedGroupsListKey) > 0 Then
        ThisWorkbook.Maps.MapsLibraries.GetMapSourceKeyComponents csBeingModifiedGroupsListKey, _
            sUID, sFolder, sFile, sCode
        Set oOriginal = ThisWorkbook.Maps.MapsLibraries.SheetByFullKey(sUID, sFolder, sFile, sCode)
    End If
    If Not oOriginal Is Nothing Then
        lLastRow = GroupsBlockLastRow(oOriginal)
        If lLastRow >= ceRNG_GLISTS_ROW_LISTS_FIRSTDATA Then
            For Each oCell In oOriginal.Range( _
                    oOriginal.Cells(ceRNG_GLISTS_ROW_LISTS_FIRSTDATA, ceRNG_GLISTS_COL_GRPDEF_SOURCEID), _
                    oOriginal.Cells(lLastRow, ceRNG_GLISTS_COL_GRPDEF_SOURCEID)).Cells
                vGrp = Trim$(CStr(oCell.Value & vbNullString))
                If Len(vGrp) > 0 Then
                    If Not dctCopyGrps.Exists(CStr(vGrp)) Then _
                        AppendNote sListNotes, lListNotes, _
                            oLoc.GetTextWith("MBX_USRWARNG_MSG_TEXT_GLSTNOTEGROUPREMOVED", CStr(vGrp))
                End If
            Next oCell
        End If
        sTransCode = ListSheetTranslationCodeName(oSheet)
        If Len(sTransCode) > 0 Then
            If ThisWorkbook.Maps.MapsLibraries.SheetByKey( _
                    ThisWorkbook.Maps.MapsLibraries.LibraryUIDOfSheet(oOriginal), sTransCode) Is Nothing Then _
                AppendNote sListNotes, lListNotes, _
                    oLoc.GetTextWith("MBX_USRWARNG_MSG_TEXT_GLSTNOTETRANSLATIONMISSING", sTransCode)
        End If
    End If

    ControlGroupsList = (lFaults = 0)

    If bSilent Then Exit Function

'---- The mark : only an explicit control enables "Save to my library"
    If ControlGroupsList Then
        csCheckedGroupsListKey = CheckedSheetKey(oSheet)
    Else
        csCheckedGroupsListKey = vbNullString
    End If

'---- The report : the faults, the retired codes, the list's own notes
    If lNotes > 0 Then
        If lNotes > clMAX_MATRIX_NOTES Then _
            sNotes = sNotes & vbNewLine & oLoc.GetTextWith("MBX_USRWARNG_MSG_TEXT_GMTXMORE", lNotes - clMAX_MATRIX_NOTES)
        sNotes = vbNewLine & vbNewLine & GetText("MBX_USRWARNG_MSG_TEXT_GROUPSMATRIXRETIREDCODES") & sNotes
    End If
    If lListNotes > 0 Then
        If lListNotes > clMAX_MATRIX_NOTES Then _
            sListNotes = sListNotes & vbNewLine & oLoc.GetTextWith("MBX_USRWARNG_MSG_TEXT_GMTXMORE", lListNotes - clMAX_MATRIX_NOTES)
        sNotes = sNotes & vbNewLine & vbNewLine & GetText("MBX_USRWARNG_MSG_TEXT_GLSTNOTESHEADER") & sListNotes
    End If

    If ControlGroupsList Then
        sMessage = GetText("MBX_USRINFOS_MSG_TEXT_GROUPSLISTVALID") & sNotes
        MsgBox sMessage, IIf(lNotes + lListNotes > 0, vbExclamation, vbInformation)
    Else
        If lFaults > clMAX_MATRIX_FAULTS Then _
            sFaults = sFaults & vbNewLine & oLoc.GetTextWith("MBX_USRWARNG_MSG_TEXT_GMTXMORE", lFaults - clMAX_MATRIX_FAULTS)
        MsgBox GetText("MBX_USRWARNG_MSG_TEXT_GROUPSLISTFAULTS") & vbNewLine & sFaults & sNotes, vbExclamation
    End If

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsGroupsListSheet.ControlGroupsList", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Reads a groups list sheet into the control engine's rows, and reports the faults of
'                   its own structure on the way
'-- Prerequisites : none
'-- Invoked       : Me>ControlGroupsList
'-- Args          : oSheet - the list sheet
'                   cDefs, cMembs, dctAllSectors - [out] the rows (see Me>CheckGroupsRows)
'                   sMode, sTitle, sLanguage, sLvlSpace, sGrpSpace - [out] the metadata
'                   sFaults, lFaults - appended to and counted
'                   bMembsRead - [out] True when the membership matrix could be read : a key column and a
'                   group column were found. False, every group would look sector-less - its caller must
'                   not conclude anything from an empty membership set
'-- N.B           : read the way a map reads it (mxMapSourceSheet>GetNewMapGroupsBySourceID) : the token
'                   (col D) names a group in the matrix - a column header in the cross-tab form, a cell
'                   of the GroupID1 column in the flat one - and the GroupID (col E) is what a map keeps.
'                   Headers and tokens are compared as written, like the map does
'-- N.B           : the sectors are read from the first key column the code-space cell declares ; the
'                   other key columns must exist, their contents are not judged. A cross-tab PARTITION is
'                   legal (a list authored by hand) : the engine refuses a sector flagged twice, as the
'                   map would
'----------------------------------------------------------
Private Sub ReadGroupsListRows( _
    ByRef oSheet As Worksheet, _
    ByRef cDefs As Collection, _
    ByRef cMembs As Collection, _
    ByRef dctAllSectors As gpcDictionary, _
    ByRef sMode As String, _
    ByRef sTitle As String, _
    ByRef sLanguage As String, _
    ByRef sLvlSpace As String, _
    ByRef sGrpSpace As String, _
    ByRef sFaults As String, _
    ByRef lFaults As Long, _
    ByRef bMembsRead As Boolean)

    On Error GoTo ErrH:

Dim oLoc        As mxMapsLocalizer
Dim dctKeyCols  As gpcDictionary      'declared key header -> its column in the matrix (0 : absent)
Dim dctTokens   As gpcDictionary      'token -> GroupID
Dim dctGroups   As gpcDictionary      'GroupID -> its first row
Dim dctGrpCols  As gpcDictionary      'matrix column -> its token (cross-tab form)
Dim avMatrix    As Variant
Dim asPairs()   As String
Dim asPair()    As String
Dim vKey        As Variant
Dim vCell       As Variant
Dim sRaw        As String, sPrimary As String, sHeader As String
Dim sTok        As String, sGrp As String, sSct As String
Dim lLastRow    As Long, lLastCol As Long, lFirstGrpCol As Long
Dim lFlatCol    As Long, lKeyCol As Long, lCol As Long, lRow As Long
Dim i           As Long
Dim bMalformed  As Boolean

    Set oLoc = ThisWorkbook.Maps.MapsLocalizer
    bMembsRead = False
    Set cDefs = New Collection
    Set cMembs = New Collection
    Set dctAllSectors = New gpcDictionary

'---- 1/ The metadata, in the cells the readers use
    sTitle = Trim$(CStr(oSheet.Cells(ceRNG_GLISTS_ROW_META_TITLE, ceRNG_GLISTS_COL_META).Value & vbNullString))
    sLanguage = Trim$(CStr(oSheet.Cells(ceRNG_GLISTS_ROW_META_LANGUAGE, ceRNG_GLISTS_COL_META).Value & vbNullString))
    sMode = UCase$(Trim$(CStr(oSheet.Cells(ceRNG_GLISTS_ROW_META_MODE, ceRNG_GLISTS_COL_META).Value & vbNullString)))

'---- 2/ The code spaces, <column>=<space> pairs : GroupID1 carries the groups' space, every other
'     column is a key column - the first one declared is where the sectors are read
    Set dctKeyCols = New gpcDictionary
    sRaw = Trim$(CStr(oSheet.Cells(ceRNG_GLISTS_ROW_META_CODESPACES, ceRNG_GLISTS_COL_META).Value & vbNullString))
    If Len(sRaw) > 0 Then
        asPairs = Split(sRaw, ThisWorkbook.PROJECTFIELDSPLITTER)
        For i = LBound(asPairs) To UBound(asPairs)
            If Len(Trim$(asPairs(i))) > 0 Then
                asPair = Split(asPairs(i), ThisWorkbook.PROJECTPAIRSPLITTER)
                If UBound(asPair) <> 1 Then
                    AppendFault sFaults, lFaults, oLoc.GetTextWith("MBX_USRWARNG_MSG_TEXT_GLSTFAULTSPACEPAIR", asPairs(i))
                    bMalformed = True
                ElseIf UCase$(Trim$(asPair(0))) = UCase$(csGLISTS_GROUPCOLHEADER) Then
                    sGrpSpace = Trim$(asPair(1))
                Else
                    If Len(sPrimary) = 0 Then
                        sPrimary = Trim$(asPair(0))
                        sLvlSpace = Trim$(asPair(1))
                    End If
                    If Not dctKeyCols.Exists(Trim$(asPair(0))) Then dctKeyCols.Add Trim$(asPair(0)), 0
                End If
            End If
        Next i
    End If
    '-- a malformed pair already says why no key column was found : one cause, one fault
    If dctKeyCols.Count = 0 And Not bMalformed Then _
        AppendFault sFaults, lFaults, GetText("MBX_USRWARNG_MSG_TEXT_GLSTFAULTNOKEYSPACE")

'---- 3/ The groups block, D to H
    Set dctTokens = New gpcDictionary
    Set dctGroups = New gpcDictionary
    lLastRow = GroupsBlockLastRow(oSheet)
    For lRow = ceRNG_GLISTS_ROW_LISTS_FIRSTDATA To lLastRow
        sTok = CStr(oSheet.Cells(lRow, ceRNG_GLISTS_COL_GRPDEF_PARENTEDID).Value & vbNullString)
        sGrp = Trim$(CStr(oSheet.Cells(lRow, ceRNG_GLISTS_COL_GRPDEF_SOURCEID).Value & vbNullString))
        If Len(Trim$(sTok)) + Len(sGrp) + _
           Len(Trim$(CStr(oSheet.Cells(lRow, ceRNG_GLISTS_COL_GRPDEF_SHORTLABEL).Value & vbNullString))) + _
           Len(Trim$(CStr(oSheet.Cells(lRow, ceRNG_GLISTS_COL_GRPDEF_LONGLABEL).Value & vbNullString))) > 0 Then
            If Len(Trim$(sTok)) = 0 Then
                AppendFault sFaults, lFaults, oLoc.GetTextWith("MBX_USRWARNG_MSG_TEXT_GLSTFAULTNOTOKEN", lRow)
            ElseIf dctTokens.Exists(sTok) Then
                AppendFault sFaults, lFaults, oLoc.GetTextWith("MBX_USRWARNG_MSG_TEXT_GLSTFAULTTOKENTWICE", lRow, sTok)
            Else
                dctTokens.Add sTok, sGrp
            End If
            If Len(sGrp) > 0 Then
                If dctGroups.Exists(sGrp) Then
                    AppendFault sFaults, lFaults, oLoc.GetTextWith("MBX_USRWARNG_MSG_TEXT_GLSTFAULTGROUPTWICE", lRow, sGrp)
                Else
                    dctGroups.Add sGrp, lRow
                End If
            End If
            cDefs.Add Array(lRow, sGrp, _
                Trim$(CStr(oSheet.Cells(lRow, ceRNG_GLISTS_COL_GRPDEF_LONGLABEL).Value & vbNullString)), _
                Trim$(CStr(oSheet.Cells(lRow, ceRNG_GLISTS_COL_GRPDEF_SHORTLABEL).Value & vbNullString)), _
                Trim$(CStr(oSheet.Cells(lRow, ceRNG_GLISTS_COL_GRPDEF_TAXONOMYID).Value & vbNullString)))
        End If
    Next lRow

'---- 4/ The membership matrix, from J : its header row. The fixed frame puts the group columns after the
'     key and label columns ; anything else there must name a token
    lLastRow = oSheet.UsedRange.Row + oSheet.UsedRange.Rows.Count - 1
    lLastCol = oSheet.UsedRange.Column + oSheet.UsedRange.Columns.Count - 1
    If lLastCol <= ceRNG_GLISTS_COL_SCTLISTS_INIT Or lLastRow < ceRNG_GLISTS_ROW_LISTS_FIRSTDATA Then
        AppendFault sFaults, lFaults, GetText("MBX_USRWARNG_MSG_TEXT_GLSTFAULTNOGROUPCOLUMN")
        Exit Sub
    End If
    avMatrix = oSheet.Range(oSheet.Cells(ceRNG_GLISTS_ROW_LISTS_HEADER, ceRNG_GLISTS_COL_SCTLISTS_INIT), _
                            oSheet.Cells(lLastRow, lLastCol)).Value
    lFirstGrpCol = ciGLISTS_KEYCOLS_COUNT + ciGLISTS_LABELCOLS_COUNT + 1
    Set dctGrpCols = New gpcDictionary
    For lCol = 1 To UBound(avMatrix, 2)
        If Not IsError(avMatrix(1, lCol)) Then
            sHeader = CStr(avMatrix(1, lCol) & vbNullString)
            If Len(Trim$(sHeader)) > 0 Then
                If dctKeyCols.Exists(sHeader) Then
                    If dctKeyCols(sHeader) = 0 Then dctKeyCols(sHeader) = lCol
                ElseIf UCase$(Trim$(sHeader)) = UCase$(csGLISTS_GROUPCOLHEADER) Then
                    lFlatCol = lCol
                ElseIf lCol >= lFirstGrpCol Then
                    If dctTokens.Exists(sHeader) Then
                        dctGrpCols.Add CStr(lCol), sHeader
                    Else
                        AppendFault sFaults, lFaults, oLoc.GetTextWith("MBX_USRWARNG_MSG_TEXT_GLSTFAULTUNKNOWNCOLUMN", sHeader)
                    End If
                End If
            End If
        End If
    Next lCol
    For Each vKey In dctKeyCols.Keys
        If dctKeyCols(vKey) = 0 Then _
            AppendFault sFaults, lFaults, oLoc.GetTextWith("MBX_USRWARNG_MSG_TEXT_GLSTFAULTKEYCOLUMN", CStr(vKey))
    Next vKey
    If lFlatCol > 0 And dctGrpCols.Count > 0 Then _
        AppendFault sFaults, lFaults, oLoc.GetTextWith("MBX_USRWARNG_MSG_TEXT_GLSTFAULTTWOFORMS", csGLISTS_GROUPCOLHEADER)
    If lFlatCol = 0 And dctGrpCols.Count = 0 Then _
        AppendFault sFaults, lFaults, GetText("MBX_USRWARNG_MSG_TEXT_GLSTFAULTNOGROUPCOLUMN")

    If Len(sPrimary) > 0 Then lKeyCol = dctKeyCols(sPrimary)
    If lKeyCol = 0 Then Exit Sub                'no sector to read : already reported
    '-- no group column : the rows would yield no membership, and every group would look sector-less
    bMembsRead = (lFlatCol > 0 Or dctGrpCols.Count > 0)
    
'---- 5/ The rows : the sector from the first key column, its groups from the flat cell or the flags.
'     The flat column wins when both forms are present, as in the map - the mix is a fault anyway
    For i = 2 To UBound(avMatrix, 1)
        lRow = ceRNG_GLISTS_ROW_LISTS_HEADER + i - 1
        If IsError(avMatrix(i, lKeyCol)) Then
            AppendFault sFaults, lFaults, oLoc.GetTextWith("MBX_USRWARNG_MSG_TEXT_GLSTFAULTCELLERROR", lRow, _
                sPrimary, oSheet.Cells(lRow, ceRNG_GLISTS_COL_SCTLISTS_INIT + lKeyCol - 1).Text)
        Else
            sSct = Trim$(CStr(avMatrix(i, lKeyCol) & vbNullString))
            If Len(sSct) > 0 Then
                If Not dctAllSectors.Exists(sSct) Then dctAllSectors.Add sSct, vbNullString
                If lFlatCol > 0 Then
                    vCell = avMatrix(i, lFlatCol)
                    If IsError(vCell) Then
                        AppendFault sFaults, lFaults, oLoc.GetTextWith("MBX_USRWARNG_MSG_TEXT_GLSTFAULTCELLERROR", lRow, _
                            csGLISTS_GROUPCOLHEADER, oSheet.Cells(lRow, ceRNG_GLISTS_COL_SCTLISTS_INIT + lFlatCol - 1).Text)
                    Else
                        sTok = Trim$(CStr(vCell & vbNullString))
                        If Len(sTok) > 0 Then
                            If dctTokens.Exists(sTok) Then
                                cMembs.Add Array(lRow, sSct, CStr(dctTokens(sTok)))
                            Else
                                AppendFault sFaults, lFaults, oLoc.GetTextWith("MBX_USRWARNG_MSG_TEXT_GLSTFAULTUNKNOWNTOKEN", lRow, sTok)
                            End If
                        End If
                    End If
                Else
                    For Each vKey In dctGrpCols.Keys
                        vCell = avMatrix(i, CLng(vKey))
                        If IsError(vCell) Then
                            AppendFault sFaults, lFaults, oLoc.GetTextWith("MBX_USRWARNG_MSG_TEXT_GLSTFAULTCELLERROR", lRow, _
                                dctGrpCols(vKey), oSheet.Cells(lRow, ceRNG_GLISTS_COL_SCTLISTS_INIT + CLng(vKey) - 1).Text)
                        ElseIf VarType(vCell) = vbBoolean Then
                            If vCell Then cMembs.Add Array(lRow, sSct, CStr(dctTokens(dctGrpCols(vKey))))
                        ElseIf Len(Trim$(CStr(vCell & vbNullString))) > 0 Then
                            '-- the map reads a flag as "= True" : a text that only looks like one is not
                            AppendFault sFaults, lFaults, oLoc.GetTextWith("MBX_USRWARNG_MSG_TEXT_GLSTFAULTFLAGVALUE", lRow, _
                                dctGrpCols(vKey), CStr(vCell))
                        End If
                    Next vKey
                End If
            End If
        End If
    Next i

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsGroupsListSheet.ReadGroupsListRows", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : The last row of a list's groups block (D to G), whatever the membership matrix's height
'-- Prerequisites : none
'-- Invoked       : Me>ControlGroupsList, >PickGroupsTaxonomyNode, >ReadGroupsListRows
'-- Args          : oSheet - the list sheet
'-- Returns       : the row ; the header row when the block is empty
'-- N.B           : the used range goes as deep as the membership matrix, often far below the last group
'----------------------------------------------------------
Private Function GroupsBlockLastRow(ByRef oSheet As Worksheet) As Long

    On Error GoTo ErrH:

Dim lCol As Long
Dim lRow As Long

    GroupsBlockLastRow = ceRNG_GLISTS_ROW_LISTS_HEADER
    For lCol = ceRNG_GLISTS_COL_GRPDEF_PARENTEDID To ceRNG_GLISTS_COL_GRPDEF_LONGLABEL
        lRow = oSheet.Cells(oSheet.Rows.Count, lCol).End(xlUp).Row
        If lRow > GroupsBlockLastRow Then GroupsBlockLastRow = lRow
    Next lCol

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsGroupsListSheet.GroupsBlockLastRow", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Counts one note of a control, and writes it while under the cap
'-- Prerequisites : none
'-- Invoked       : Me>ControlGroupsList
'-- Args          : sNotes - the notes written, appended to ; lNotes - the notes counted ; sNote - the line
'-- N.B           : twin of Me>AppendFault, capped at clMAX_MATRIX_NOTES
'----------------------------------------------------------
Private Sub AppendNote(ByRef sNotes As String, ByRef lNotes As Long, ByVal sNote As String)
    lNotes = lNotes + 1
    If lNotes <= clMAX_MATRIX_NOTES Then sNotes = sNotes & vbNewLine & sNote
End Sub

'----------------------------------------------------------
'-- Purpose       : Opens a groups list for modification : a working copy in the active workbook, the
'                   original left untouched until the copy is saved (Me>SaveGroupsListCopy)
'-- Prerequisites : the active workbook is a user workbook - the ribbon hides the command on a library
'-- Invoked       : Me>ProcessGroupsLists
'-- Args          : sListCodeName - the list, as the objects form names it
'-- N.B           : a list is never edited in its library : a product list rewritten on the user's machine
'                   would lose the change at the next update. The copy is made like a source's
'                   (mxMapsLibraries>CopySheetToActiveWorkbook), and the full key of the original is
'                   kept : a codename alone answers the first homonym, user libraries first
'-- N.B           : one modification at a time - like a matrix : a copy still open is named, nothing starts
'-- N.B           : the hold covers the activation only : a hold never spans the user's hand
'----------------------------------------------------------
Private Sub StartGroupsListModification(ByVal sListCodeName As String)

    On Error GoTo ErrH:

Dim oOriginal   As Worksheet
Dim oCopy       As Worksheet
Dim oPending    As Worksheet
Dim oLibrary    As mxMapsLibrary
Dim sMessage    As String

    Set oPending = PendingGroupsListCopy()
    If Not oPending Is Nothing Then
        MsgBox GetText("MBX_USRWARNG_MSG_TEXT_GROUPSLISTCOPYPENDING") & vbCrLf & vbCrLf & _
               oPending.Parent.Name & " > " & oPending.Name, vbExclamation, _
               GetText("MBX_USRWARNG_MSG_TITL_GROUPSLISTCOPYPENDING")
        Exit Sub
    End If

    With ThisWorkbook.Maps.MapsLibraries
        Set oOriginal = .RequiredSheetByCodeName(sListCodeName)
        Set oLibrary = .LibraryOfSheet(oOriginal)
        If oLibrary Is Nothing Then _
            Err.Raise peERR_ERRHDL_CODENBR_SHEETWRONGLIBRARY, "mxMapsGroupsListSheet.StartGroupsListModification", _
                "The groups list " & sListCodeName & " lives in no library."
        csBeingModifiedGroupsListKey = .MakeMapSourceKey(oOriginal)
        csCheckedGroupsListKey = vbNullString
        Set oCopy = .CopySheetToActiveWorkbook(oOriginal)
    End With
    If oCopy Is Nothing Then _
        Err.Raise peERR_ERRHDL_CODENBR_SHEETNOTFOUND, "mxMapsGroupsListSheet.StartGroupsListModification", _
            "No working copy of the groups list " & sListCodeName & " could be made."

    Dim mxShtSwitchHold As mxMapsSheetSwitchByCodeHold
    Set mxShtSwitchHold = ThisWorkbook.Maps.BeginSheetSwitchByCodeHold
    oCopy.Activate
    Set mxShtSwitchHold = Nothing
    mmodCustomRibbon.DisplayMapeXlsmTab

    sMessage = ThisWorkbook.Maps.MapsLocalizer.GetTextWith("MBX_USRINFOS_MSG_TEXT_GROUPSLISTCOPYMADE", _
                   CStr(oOriginal.Cells(ceRNG_GLISTS_ROW_META_TITLE, ceRNG_GLISTS_COL_META).Value & vbNullString))
    If Not oLibrary.IsWritable Then _
        sMessage = sMessage & vbNewLine & vbNewLine & GetText("MBX_USRINFOS_MSG_TEXT_GROUPSLISTCOPYSHIPPED")
    MsgBox sMessage, vbInformation, GetText("MBX_USRINFOS_MSG_TITL_GROUPSLISTCOPYMADE")

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsGroupsListSheet.StartGroupsListModification", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : The working copy of a groups list in progress, if any, in any open workbook
'-- Prerequisites : none
'-- Invoked       : Me>StartGroupsListModification
'-- Args          : none
'-- Returns       : the copy, or Nothing
'-- N.B           : twin of Me>PendingGroupsMatrix. A copy lives until it is saved or deleted, so any list
'                   sheet outside a library is one in progress
'----------------------------------------------------------
Private Function PendingGroupsListCopy() As Worksheet

    On Error GoTo ErrH:

Dim oWbk    As Workbook
Dim oSheet  As Worksheet

    For Each oWbk In Application.Workbooks
        If Not oWbk Is ThisWorkbook Then
            For Each oSheet In ThisWorkbook.Maps.MapsSheets.SheetsOfType(peOBJ_MTYPES_SHTTYPE_GROUPS, oWbk)
                If ThisWorkbook.Maps.MapsSheets.IsAGroupsListWorkingCopy(oSheet) Then
                    Set PendingGroupsListCopy = oSheet
                    Exit Function
                End If
            Next oSheet
        End If
    Next oWbk

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsGroupsListSheet.PendingGroupsListCopy", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Saves the working copy of a groups list : over its original, or as a new list
'-- Prerequisites : the active sheet is a groups list working copy that passed an explicit control
'-- Invoked       : mmodCustomRibbon>RCbAddGroupsListToLibrary
'-- Args          : none
'-- N.B           : twin of mxMapSourceSheet>FinalizeMapSource. Replacing is offered only where a save can
'                   succeed - the original's library writable : a user library, or any in the dev build.
'                   Its content is overwritten (mxMapsSheets>ReplaceSheetContents) : the sheet, its
'                   codename - which is all a map keeps of its list - and its translation pointer stay.
'                   Otherwise the copy becomes a new list in the target library : named by the user,
'                   prefilled with the original's name - two lists of one name would be told apart by
'                   nothing in the drawing wizard -, and the original's translation matrix follows it
'                   (mxMapsTranslationAuthoring>DeriveTranslationMatrix)
'-- N.B           : the control runs again, silent : a change made after the explicit one is caught here
'-- N.B           : the original is found by the full key kept at the start. Lost - a VBA reset, or the
'                   original deleted since -, the copy can only become a new list
'----------------------------------------------------------
Public Sub SaveGroupsListCopy()

    On Error GoTo ErrH:

Dim oCopy           As Worksheet
Dim oOriginal       As Worksheet
Dim oNewSheet       As Worksheet
Dim oOrigLibrary    As mxMapsLibrary
Dim oTargetLibrary  As mxMapsLibrary
Dim oLoc            As mxMapsLocalizer
Dim sUID            As String, sFolder As String, sFile As String, sCode As String
Dim sTitle          As String, sNewCode As String, sMessage As String
Dim bReplace        As Boolean

    If ActiveSheet Is Nothing Then Exit Sub
    If Not ThisWorkbook.Maps.MapsSheets.IsAGroupsListSheet(ActiveSheet.CodeName) Then Exit Sub
    If Not ThisWorkbook.Maps.MapsSheets.IsAGroupsListWorkingCopy(ActiveSheet) Then Exit Sub
    Set oCopy = ActiveSheet
    Set oLoc = ThisWorkbook.Maps.MapsLocalizer

    If Not Me.ControlGroupsList(oCopy.CodeName, True) Then
        Me.ControlGroupsList oCopy.CodeName         'reports the faults
        Exit Sub
    End If

'---- The original, and whether it can be replaced
    If Len(csBeingModifiedGroupsListKey) > 0 Then
        ThisWorkbook.Maps.MapsLibraries.GetMapSourceKeyComponents csBeingModifiedGroupsListKey, _
            sUID, sFolder, sFile, sCode
        Set oOriginal = ThisWorkbook.Maps.MapsLibraries.SheetByFullKey(sUID, sFolder, sFile, sCode)
    End If
    If Not oOriginal Is Nothing Then
        Set oOrigLibrary = ThisWorkbook.Maps.MapsLibraries.LibraryOfSheet(oOriginal)
        If Not oOrigLibrary Is Nothing Then bReplace = oOrigLibrary.IsWritable
    End If

'---- Confirmation comes before anything is written ; cancelling has touched nothing
    If bReplace Then
        Select Case MsgBox(GetText("MBX_USRWARNG_MSG_TEXT_REPLACEGROUPSLIST"), vbExclamation + vbYesNoCancel, _
                           GetText("MBX_USRWARNG_MSG_TITL_REPLACEGROUPSLIST"))
            Case vbYes
            Case vbNo
                bReplace = False
            Case Else
                AbandonGroupsListSave oCopy
                Exit Sub
        End Select
    End If

    If bReplace Then
'---- Over the original : its content only
        With ThisWorkbook.Maps.MapsSheets
            .ReplaceSheetContents oOriginal, oCopy
            .DeleteSheet oCopy
        End With
        oOrigLibrary.SaveLibrary
        sMessage = oLoc.GetTextWith("MBX_USRINFOS_MSG_TEXT_GROUPSLISTREPLACED", _
                       CStr(oOriginal.Cells(ceRNG_GLISTS_ROW_META_TITLE, ceRNG_GLISTS_COL_META).Value & vbNullString), _
                       oOrigLibrary.FileName)
    Else
'---- A new list : the target library writable, checked before anything moves
        Set oTargetLibrary = ThisWorkbook.Maps.MapsLibraries.WriteTargetLibrary(, False)
        If Not oTargetLibrary Is Nothing Then
            If Not oTargetLibrary.IsWritable Then
                MsgBox GetText("MBX_USRWARNG_MSG_TEXT_LIBRARYREADONLY") & vbCrLf & vbCrLf & oTargetLibrary.FullPath, _
                       vbExclamation, GetText("MBX_USRWARNG_MSG_TITL_LIBRARYREADONLY")
                Exit Sub
            End If
        End If
        sTitle = Trim$(InputBox(GetText("MBX_USRINFOS_MSG_TEXT_GROUPSLISTNEWTITLE"), _
                                GetText("MBX_USRINFOS_MSG_TITL_GROUPSLISTNEWTITLE"), _
                                CStr(oCopy.Cells(ceRNG_GLISTS_ROW_META_TITLE, ceRNG_GLISTS_COL_META).Value & vbNullString)))
        If Len(sTitle) = 0 Then
            AbandonGroupsListSave oCopy
            Exit Sub
        End If
        oCopy.Cells(ceRNG_GLISTS_ROW_META_TITLE, ceRNG_GLISTS_COL_META).Value = sTitle

        With ThisWorkbook.Maps.MapsLibraries
            sNewCode = .MoveSheetToLibrary(oCopy.Name)
            Set oTargetLibrary = .WriteTargetLibrary(, False)
            '-- looked up in the library it was moved to : the same codename may sit in another one
            Set oNewSheet = oTargetLibrary.SheetByCodeName(sNewCode)
        End With
        '-- the inherited translation pointer names a sheet of the original's library : the matrix follows,
        '   or the pointer is cleared
        ThisWorkbook.Maps.MapsTranslationAuthoring.DeriveTranslationMatrix oOriginal, oNewSheet
        oTargetLibrary.SaveLibrary
        sMessage = oLoc.GetTextWith("MBX_USRINFOS_MSG_TEXT_GROUPSLISTSAVEDNEW", sTitle, oTargetLibrary.FileName)
    End If

    csBeingModifiedGroupsListKey = vbNullString
    csCheckedGroupsListKey = vbNullString
    '-- the catalogue pairs sources with lists : its index is stale
    ThisWorkbook.Maps.MapsSourcesSearch.Invalidate

    MsgBox sMessage, vbInformation, GetText("MBX_USRINFOS_MSG_TITL_GROUPSLISTSAVED")

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsGroupsListSheet.SaveGroupsListCopy", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : A save of a list's working copy called off : offers to delete the copy
'-- Prerequisites : none
'-- Invoked       : Me>SaveGroupsListCopy
'-- Args          : oCopy - the working copy
'-- N.B           : twin of the cancel branch of mxMapSourceSheet>FinalizeMapSource. Kept, the copy can be
'                   saved later ; deleted, the modification is over
'----------------------------------------------------------
Private Sub AbandonGroupsListSave(ByRef oCopy As Worksheet)

    On Error GoTo ErrH:

    If MsgBox(GetText("MBX_USRWARNG_MSG_TEXT_DELETEAFTERNONIMPORT"), vbOKCancel) = vbOK Then
        ThisWorkbook.Maps.MapsSheets.DeleteSheet oCopy
        csBeingModifiedGroupsListKey = vbNullString
        csCheckedGroupsListKey = vbNullString
    End If

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsGroupsListSheet.AbandonGroupsListSave", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : The translation pointer of a groups list sheet : its companion GrpT codename
'-- Prerequisites : none
'-- Invoked       : Me>ControlGroupsList ; mxMapsTranslationAuthoring>DeriveTranslationMatrix
'-- Args          : oSheet - the list sheet
'-- Returns       : the codename, or ""
'-- N.B           : on the sheet itself, not by codename : Me>GroupsListTranslationSheetCodeName resolves
'                   the first homonym across the libraries, user ones first - a product list and its user
'                   copy may share a codename
'----------------------------------------------------------
Public Function ListSheetTranslationCodeName(ByRef oSheet As Worksheet) As String

    On Error GoTo ErrH:

    ListSheetTranslationCodeName = Trim$(CStr( _
        oSheet.Cells(ceRNG_GLISTS_ROW_META_TRANSCODE, ceRNG_GLISTS_COL_META).Value & vbNullString))

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsGroupsListSheet.ListSheetTranslationCodeName", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Stamps the translation pointer of a groups list sheet
'-- Prerequisites : none
'-- Invoked       : mxMapsTranslationAuthoring>DeriveTranslationMatrix
'-- Args          : oSheet - the list sheet ; sCode - the GrpT codename, "" to clear
'-- N.B           : twin of Me>ListSheetTranslationCodeName, for the same reason
'----------------------------------------------------------
Public Sub SetListSheetTranslationCodeName(ByRef oSheet As Worksheet, ByVal sCode As String)

    On Error GoTo ErrH:

    oSheet.Cells(ceRNG_GLISTS_ROW_META_TRANSCODE, ceRNG_GLISTS_COL_META).Value = sCode

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsGroupsListSheet.SetListSheetTranslationCodeName", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Whether a sheet is the groups matrix, or the groups list working copy, that last passed
'                   an explicit control
'-- Prerequisites : none
'-- Invoked       : mmodCustomRibbon>RCbAddGroupsListToLibraryGetEnabled
'-- Args          : oSheet - any sheet (the active one, from the ribbon)
'-- Returns       : True when "Add to my library" / "Save to my library" may run on it
'-- N.B           : session marks, like a map source's DataTableChecked : they die with Excel, and are
'                   cleared when a matrix is created or turned into its list, when a list copy is started,
'                   saved or deleted - a new sheet may get the codename of a deleted one. One mark per form,
'                   so that controlling a list copy leaves a matrix in progress checked
'----------------------------------------------------------
Public Function IsCheckedGroupsSheet(ByVal oSheet As Object) As Boolean

    On Error GoTo ErrH:

Dim sKey As String

    If oSheet Is Nothing Then Exit Function
    If TypeName(oSheet) <> "Worksheet" Then Exit Function
    sKey = CheckedSheetKey(oSheet)
    If Len(csCheckedGroupsMatrixKey) > 0 And sKey = csCheckedGroupsMatrixKey Then IsCheckedGroupsSheet = True
    If Len(csCheckedGroupsListKey) > 0 And sKey = csCheckedGroupsListKey Then IsCheckedGroupsSheet = True

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsGroupsListSheet.IsCheckedGroupsSheet", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : The key of a "checked" mark : the sheet's workbook and its codename
'-- Prerequisites : none
'-- Invoked       : Me>ControlGroupsList, >ControlGroupsMatrix, >IsCheckedGroupsSheet
'-- Args          : oSheet - the matrix or the list working copy
'-- Returns       : "<workbook full name>|<codename>"
'----------------------------------------------------------
Private Function CheckedSheetKey(ByRef oSheet As Worksheet) As String

    On Error GoTo ErrH:

    CheckedSheetKey = oSheet.Parent.FullName & "|" & oSheet.CodeName

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsGroupsListSheet.CheckedSheetKey", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Turns a filled groups matrix into a groups list : controls it, spawns the
'                   Grps template, writes the groups block, the metadata and the membership
'                   matrix, then moves the sheet into the user library
'-- Prerequisites : the GMtx passes ControlGroupsMatrix
'-- Invoked       : mmodCustomRibbon>RCbAddGroupsListToLibrary
'-- Args          : sGMtxCodeName - the matrix sheet ; empty = the active sheet
'-- Returns       : the codename the list ends up with in the library, or an empty string
'-- N.B           : the list is generated from the matrix, a flat table that the user can read, sort and
'                   paste into
'-- N.B           : once the list is in its library the matrix is deleted - like a source sheet that
'                   leaves for its library : a list is modified through 'workflow' 5.3, and a single
'                   matrix in progress is what ufMapeXlsmObjects guards (Me>PendingGroupsMatrix). Its
'                   workbook is saved when it is a library
'-- N.B           : the template's labels are written in the interface language (Me>WriteSheetLabels) ;
'                   the membership headers (KEY1.., Label1.., GroupID1, the group tokens) are tokens the
'                   code reads, language-invariant, never localized. The translation pointer is emptied :
'                   the template's hint "[codename ...]" would read as a matrix codename, and the list
'                   would never be offered a matrix
'-- N.B           : the free label columns of the membership block carry the sector's long label (Label1)
'                   and short label (Label2), read in the source : for reading only, no code reads them
'                   back
'-- N.B           : the closing message says what was made, where, and what comes next, and offers the
'                   translation matrix of the list
'----------------------------------------------------------
Public Function GenerateGroupsListFromMatrix( _
    Optional ByVal sGMtxCodeName As String = vbNullString) As String

    On Error GoTo ErrH:

Dim oGMtx        As Worksheet
Dim oList        As Worksheet
Dim avTable      As Variant
Dim asGroups()
Dim avBlock()    As Variant
Dim avMatrix()   As Variant
Dim dctGrpLong   As gpcDictionary
Dim dctGrpShort  As gpcDictionary
Dim dctGrpTaxo   As gpcDictionary
Dim dctSctGrps   As gpcDictionary
Dim vKey         As Variant
Dim sMode        As String, sKeyHeader As String
Dim sSct         As String, sGrp As String
Dim lRows        As Long
Dim i            As Long, j As Long, n As Long
Dim oGMtxLibrary As mxMapsLibrary
Dim oListLibrary As mxMapsLibrary
Dim oLoc         As mxMapsLocalizer
Dim dctSctLbl    As gpcDictionary
Dim avSectors    As Variant
Dim sTitle       As String, sLvlSpace As String, sGrpSpace As String, sMessage As String

    If Len(sGMtxCodeName) = 0 Then
        If ActiveSheet Is Nothing Then Exit Function
        sGMtxCodeName = ActiveSheet.CodeName
    End If
    If Not Me.ControlGroupsMatrix(sGMtxCodeName, True) Then
        Me.ControlGroupsMatrix sGMtxCodeName        'reports the faults
        Exit Function
    End If

    Set oGMtx = ThisWorkbook.Maps.MapsSheets.SetRequiredSheetByCodeName(ActiveWorkbook, sGMtxCodeName)
    Set oLoc = ThisWorkbook.Maps.MapsLocalizer
    sMode = UCase$(GMtxMeta(oGMtx, ciRNG_GMTX_META_MODE))
    '-- read now : the matrix is deleted before the closing message
    sTitle = GMtxMeta(oGMtx, ciRNG_GMTX_META_TITLE)
    sLvlSpace = GMtxMeta(oGMtx, ciRNG_GMTX_META_CODESPACE)
    sGrpSpace = GMtxMeta(oGMtx, ciRNG_GMTX_META_GRPCODESPACE)

'---- The sectors' own labels, from the source : Label1 the long one, Label2 the short one
    Set dctSctLbl = New gpcDictionary
    avSectors = SourceOfMatrix(oGMtx).GetSourceSectorsAtLevel(CInt(Val(GMtxMeta(oGMtx, ciRNG_GMTX_META_LEVEL))))
    If IsArray(avSectors) Then
        For i = LBound(avSectors, 1) To UBound(avSectors, 1)
            dctSctLbl(CStr(avSectors(i, 1))) = Array(avSectors(i, 2), avSectors(i, 3))
        Next i
    End If

'---- Reads the flat table : sector -> its groups, and each group's labels
    lRows = oGMtx.UsedRange.Row + oGMtx.UsedRange.Rows.Count - 1
    avTable = oGMtx.Range(oGMtx.Cells(ciRNG_GMTX_ROW_FIRSTDATA, ciRNG_GMTX_COL_SOURCEID), _
                          oGMtx.Cells(lRows, ciRNG_GMTX_COL_GRPTAXONOMYID)).Value

    Set dctGrpLong = New gpcDictionary
    Set dctGrpShort = New gpcDictionary
    Set dctGrpTaxo = New gpcDictionary
    Set dctSctGrps = New gpcDictionary
    For i = LBound(avTable, 1) To UBound(avTable, 1)
        sSct = Trim$(CStr(avTable(i, ciRNG_GMTX_COL_SOURCEID) & vbNullString))
        sGrp = Trim$(CStr(avTable(i, ciRNG_GMTX_COL_GRPID) & vbNullString))
        If Len(sSct) > 0 And Len(sGrp) > 0 Then
            If Not dctGrpLong.Exists(sGrp) Then
                dctGrpLong(sGrp) = Trim$(CStr(avTable(i, ciRNG_GMTX_COL_GRPLONGLABEL) & vbNullString))
                dctGrpShort(sGrp) = Trim$(CStr(avTable(i, ciRNG_GMTX_COL_GRPSHORTLABEL) & vbNullString))
                If Len(dctGrpShort(sGrp)) = 0 Then dctGrpShort(sGrp) = dctGrpLong(sGrp)
            End If
        '-- optional : a group with no node is never offered under one. Its first non-empty node is taken,
        '   as some of its rows may be left blank. ControlGroupsMatrix has already refused an unknown node,
        '   and two different ones
            If Not dctGrpTaxo.Exists(sGrp) Then dctGrpTaxo(sGrp) = vbNullString
            If Len(dctGrpTaxo(sGrp)) = 0 Then _
                dctGrpTaxo(sGrp) = Trim$(CStr(avTable(i, ciRNG_GMTX_COL_GRPTAXONOMYID) & vbNullString))
            '-- TAGS : a sector carries several groups, kept as a joined list
            If dctSctGrps.Exists(sSct) Then
                dctSctGrps(sSct) = dctSctGrps(sSct) & "|" & sGrp
            Else
                dctSctGrps(sSct) = sGrp
            End If
        End If
    Next i

'---- Groups in alphabetical order : stable from one generation to the next, so a list keeps
'     its columns - and the colors a map gave them
    ReDim asGroups(1 To dctGrpLong.Count)
    n = 0
    For Each vKey In dctGrpLong.Keys
        n = n + 1
        asGroups(n) = CStr(vKey)
    Next
    fmodArraysFunctions.Sort asGroups, LBound(asGroups), UBound(asGroups)

'---- Spawns the list : minted in the library, authored in the visible workbook
    Application.ScreenUpdating = False
    Set oList = ThisWorkbook.Maps.MapsLibraries.CopySheetToActiveWorkbook( _
                    ThisWorkbook.Maps.MapsSheets.TemplateSheet(peOBJ_MTYPES_SHTTYPE_GROUPS))
    oList.Name = oList.CodeName

'---- The template's texts, in the interface language ; the translation pointer starts empty
    WriteSheetLabels oList, ceRNG_GLISTS_ROW_LISTS_HEADER, ceRNG_GLISTS_COL_META_LABEL, True, Array( _
        "WKS_GRPSLIST_CLL_VLUE_HEADERMETALABELS", "WKS_GRPSLIST_CLL_VLUE_HEADERMETAVALUES")
    WriteSheetLabels oList, ceRNG_GLISTS_ROW_LISTS_HEADER, ceRNG_GLISTS_COL_GRPDEF_PARENTEDID, True, Array( _
        "WKS_GRPSLIST_CLL_VLUE_HEADERGROUPID", "WKS_GRPSLIST_CLL_VLUE_HEADERGROUPSHORTID", _
        "WKS_GRPSLIST_CLL_VLUE_HEADERSHORTLABEL", "WKS_GRPSLIST_CLL_VLUE_HEADERLONGLABEL", _
        "WKS_GRPSLIST_CLL_VLUE_HEADERTAXONOMYNODE")
    WriteSheetLabels oList, ceRNG_GLISTS_ROW_META_TITLE, ceRNG_GLISTS_COL_META_LABEL, False, Array( _
        "WKS_GRPSLIST_CLL_VLUE_METATITLE", "WKS_GRPSLIST_CLL_VLUE_METALANGUAGE", _
        "WKS_GRPSLIST_CLL_VLUE_METATRANSLATION", "WKS_GRPSLIST_CLL_VLUE_METACODESPACES", _
        "WKS_GRPSLIST_CLL_VLUE_METAMODE")
    oList.Cells(ceRNG_GLISTS_ROW_META_TRANSCODE, ceRNG_GLISTS_COL_META).ClearContents

'---- Groups block : the ParentedID is the matrix header token, the SourceID the GroupID key.
'     Indexed with peFCT_GLISTS_COLINDXS, the array's contract (1-5), never with ceRNG_GLISTS_COL_*, which
'     numbers sheet columns (D-H = 4-8) : only the write below is a sheet address
    ReDim avBlock(1 To UBound(asGroups), 1 To peFCT_GLISTS_COLINDX_TAXONOMYID)
    For i = 1 To UBound(asGroups)
        avBlock(i, peFCT_GLISTS_COLINDX_PARENTEDID) = asGroups(i)
        avBlock(i, peFCT_GLISTS_COLINDX_SOURCEID) = asGroups(i)
        avBlock(i, peFCT_GLISTS_COLINDX_SHORTLABEL) = dctGrpShort(asGroups(i))
        avBlock(i, peFCT_GLISTS_COLINDX_LONGLABEL) = dctGrpLong(asGroups(i))
        avBlock(i, peFCT_GLISTS_COLINDX_TAXONOMYID) = dctGrpTaxo(asGroups(i))
    Next i
    oList.Cells(ceRNG_GLISTS_ROW_LISTS_FIRSTDATA, ceRNG_GLISTS_COL_GRPDEF_PARENTEDID) _
         .Resize(UBound(avBlock, 1), peFCT_GLISTS_COLINDX_TAXONOMYID).NumberFormat = "@"
    oList.Cells(ceRNG_GLISTS_ROW_LISTS_FIRSTDATA, ceRNG_GLISTS_COL_GRPDEF_PARENTEDID) _
         .Resize(UBound(avBlock, 1), peFCT_GLISTS_COLINDX_TAXONOMYID).Value = avBlock

'---- Metadata
    oList.Cells(ceRNG_GLISTS_ROW_META_TITLE, ceRNG_GLISTS_COL_META).Value = GMtxMeta(oGMtx, ciRNG_GMTX_META_TITLE)
    oList.Cells(ceRNG_GLISTS_ROW_META_LANGUAGE, ceRNG_GLISTS_COL_META).Value = GMtxMeta(oGMtx, ciRNG_GMTX_META_LANGUAGE)
    '-- Two pairs when the groups are a code space too : the key column carries the sectors' space,
    '   GroupID1 the groups'. The cell is a pair list by design, so declaring the
    '   groups costs no new metadata row - and a list whose groups name a code space can act
    '   as a level over the map source declaring it
    oList.Cells(ceRNG_GLISTS_ROW_META_CODESPACES, ceRNG_GLISTS_COL_META).Value = _
        csGLISTS_DEFAULTKEYHEADER & "1" & ThisWorkbook.PROJECTPAIRSPLITTER & _
        GMtxMeta(oGMtx, ciRNG_GMTX_META_CODESPACE) & _
        IIf(Len(GMtxMeta(oGMtx, ciRNG_GMTX_META_GRPCODESPACE)) = 0, vbNullString, _
            ThisWorkbook.PROJECTFIELDSPLITTER & csGLISTS_GROUPCOLHEADER & _
            ThisWorkbook.PROJECTPAIRSPLITTER & GMtxMeta(oGMtx, ciRNG_GMTX_META_GRPCODESPACE))
    oList.Cells(ceRNG_GLISTS_ROW_META_MODE, ceRNG_GLISTS_COL_META).Value = sMode

    '---- Membership matrix, written in one shot over the fixed frame : 5 key columns, 2 free label
    '     columns, then the groups. A generated list fills the first key and the groups ; the
    '     spare slots get their headers all the same, so the frame stays legible and a hand-added
    '     alternate key has a named place to go
    '     Two storage forms, decided by the mode :
    '     TAGS mode     -> Cross-tab, one boolean column per group. A sector belongs to several groups at once
    '     PARTITION mode -> Flat, one column holding the group's token. A partition is single-valued by definition
    Dim lFirstGrpCol As Long, bFlat As Boolean
    lFirstGrpCol = ciGLISTS_KEYCOLS_COUNT + ciGLISTS_LABELCOLS_COUNT
    bFlat = (sMode = csMODE_PARTITION)
    If bFlat Then
        ReDim avMatrix(1 To dctSctGrps.Count + 1, 1 To lFirstGrpCol + 1)
    Else
        ReDim avMatrix(1 To dctSctGrps.Count + 1, 1 To lFirstGrpCol + UBound(asGroups))
    End If

    For j = 1 To ciGLISTS_KEYCOLS_COUNT
        avMatrix(1, j) = csGLISTS_DEFAULTKEYHEADER & CStr(j)
    Next j
    For j = 1 To ciGLISTS_LABELCOLS_COUNT
        avMatrix(1, ciGLISTS_KEYCOLS_COUNT + j) = "Label" & CStr(j) 'N.B: constant
    Next j
    If bFlat Then
        avMatrix(1, lFirstGrpCol + 1) = csGLISTS_GROUPCOLHEADER
    Else
        For j = 1 To UBound(asGroups)
            avMatrix(1, lFirstGrpCol + j) = asGroups(j)
        Next j
    End If

    Dim sSep As String: sSep = ThisWorkbook.PROJECTFIELDSPLITTER
    i = 1
    For Each vKey In dctSctGrps.Keys
        i = i + 1
        avMatrix(i, 1) = CStr(vKey)
        If dctSctLbl.Exists(CStr(vKey)) Then
            avMatrix(i, ciGLISTS_KEYCOLS_COUNT + 1) = dctSctLbl(CStr(vKey))(0)     'Label1 : long label
            avMatrix(i, ciGLISTS_KEYCOLS_COUNT + 2) = dctSctLbl(CStr(vKey))(1)     'Label2 : short label
        End If
If bFlat Then
        '-- ControlGroupsMatrix has already refused a sector assigned twice in PARTITION mode, and
        '   this procedure will not run without it. Fail loud all the same : this is the one place
        '   where a second group would be silently dropped instead of raising downstream, the flat
        '   form having no room to carry it
            If InStr(1, dctSctGrps(vKey), sSep) > 0 Then _
                Err.Raise peERR_ERRHDL_CODENBR_GROUPSLISTMODEMALFORMED, _
                    "mxMapsGroupsListSheet.GenerateGroupsListFromMatrix", _
                    "Sector '" & CStr(vKey) & "' carries several groups ('" & _
                    dctSctGrps(vKey) & "') in a list declared as a PARTITION."
            avMatrix(i, lFirstGrpCol + 1) = dctSctGrps(vKey)
        Else
            For j = 1 To UBound(asGroups)
                avMatrix(i, lFirstGrpCol + j) = _
                    (InStr(1, sSep & dctSctGrps(vKey) & sSep, sSep & asGroups(j) & sSep) > 0)
            Next j
        End If
    Next
    
    '-- the key columns carry IDs : text format over the whole written height, or "01" becomes 1
    oList.Cells(ceRNG_GLISTS_ROW_LISTS_HEADER, ceRNG_GLISTS_COL_SCTLISTS_INIT) _
         .Resize(UBound(avMatrix, 1), ciGLISTS_KEYCOLS_COUNT).NumberFormat = "@"
    '-- ... and so does the flat group column, for the same reason : a group token is an ID, and a
    '   numeric-looking one would lose its leading zeros or its type
    If bFlat Then _
        oList.Cells(ceRNG_GLISTS_ROW_LISTS_HEADER, _
                    ceRNG_GLISTS_COL_SCTLISTS_INIT + lFirstGrpCol) _
             .Resize(UBound(avMatrix, 1), 1).NumberFormat = "@"

    oList.Cells(ceRNG_GLISTS_ROW_LISTS_HEADER, ceRNG_GLISTS_COL_SCTLISTS_INIT) _
         .Resize(UBound(avMatrix, 1), UBound(avMatrix, 2)).Value = avMatrix

'---- Into the user library, where every map can reach it - the one MoveSheetToLibrary targets
    GenerateGroupsListFromMatrix = ThisWorkbook.Maps.MapsLibraries.MoveSheetToLibrary(oList.Name)
    Set oListLibrary = ThisWorkbook.Maps.MapsLibraries.WriteTargetLibrary()

'---- The matrix has done its work : it goes, and its workbook is saved when it is a library (a matrix
'     authored with a library as the active workbook lands there). Its library is read before the delete
    Set oGMtxLibrary = ThisWorkbook.Maps.MapsLibraries.LibraryOfSheet(oGMtx)
    ThisWorkbook.Maps.MapsSheets.DeleteSheet oGMtx
    csCheckedGroupsMatrixKey = vbNullString     'the checked matrix is gone
    
    If Not oGMtxLibrary Is Nothing Then oGMtxLibrary.SaveLibrary

    Application.ScreenUpdating = True

'---- What was made, where, what comes next ; and the translation matrix, offered now
    sMessage = oLoc.GetTextWith("MBX_USRINFOS_MSG_TEXT_GROUPSLISTREGISTERED", _
                   sTitle, oListLibrary.FileName, UBound(asGroups), dctSctGrps.Count)
    If Len(sLvlSpace) > 0 Then _
        sMessage = sMessage & vbNewLine & vbNewLine & _
                   oLoc.GetTextWith("MBX_USRINFOS_MSG_TEXT_GROUPSLISTREGISTEREDLEVEL", sLvlSpace)
    If Len(sGrpSpace) > 0 Then _
        sMessage = sMessage & IIf(Len(sLvlSpace) > 0, " ", vbNewLine & vbNewLine) & _
                   oLoc.GetTextWith("MBX_USRINFOS_MSG_TEXT_GROUPSLISTREGISTEREDGROUPS", sGrpSpace)
    sMessage = sMessage & vbNewLine & vbNewLine & GetText("MBX_USRINFOS_MSG_TEXT_GROUPSLISTREGISTEREDNEXT") & _
               vbNewLine & vbNewLine & GetText("MBX_USRINFOS_MSG_TEXT_GROUPSLISTREGISTEREDTRANSLATE")
    If MsgBox(sMessage, vbYesNo + vbQuestion, GetText("MBX_USRINFOS_MSG_TITL_GROUPSLISTREGISTERED")) = vbYes Then _
        ThisWorkbook.Maps.MapsTranslationAuthoring.CreateTranslationMatrix _
            peOBJ_MTYPES_SHTTYPE_GROUPSTRANSLATION, GenerateGroupsListFromMatrix

    Exit Function

ErrH:
    Application.ScreenUpdating = True
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsGroupsListSheet.GenerateGroupsListFromMatrix", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : The groups matrix in progress, if any : a GMtx sheet in any open workbook
'-- Prerequisites : none
'-- Invoked       : ufMapeXlsmObjects>UserForm_QueryClose
'-- Args          : none
'-- Returns       : the matrix sheet, or Nothing
'-- N.B           : one matrix at a time : a matrix lives until its list is generated, then it is deleted
'                   (Me>GenerateGroupsListFromMatrix), so any GMtx sheet still open is one in progress.
'                   Every open workbook is looked at, libraries included - a matrix authored while a
'                   library was the active workbook lands there
'----------------------------------------------------------
Public Function PendingGroupsMatrix() As Worksheet

    On Error GoTo ErrH:

Dim oWbk        As Workbook
Dim cMatrices   As Collection

    For Each oWbk In Application.Workbooks
        If Not oWbk Is ThisWorkbook Then
            Set cMatrices = ThisWorkbook.Maps.MapsSheets.SheetsOfType(peOBJ_MTYPES_SHTTYPE_GROUPSMATRIX, oWbk)
            If cMatrices.Count > 0 Then
                Set PendingGroupsMatrix = cMatrices(1)
                Exit Function
            End If
        End If
    Next oWbk

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsGroupsListSheet.PendingGroupsMatrix", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Writes localized texts into consecutive cells of a sheet - a header row or a label
'                   column - from LocalizedStrings keys, in the interface language
'-- Prerequisites : none
'-- Invoked       : Me>CreateGroupsMatrixSheet, >GenerateGroupsListFromMatrix
'-- Args          : oSheet  - the sheet
'                   lRow    - first cell's row
'                   lCol    - first cell's column
'                   bAcross - True : along the row ; False : down the column
'                   vKeys   - the keys, in cell order
'-- N.B           : the template sheets keep only the formatting : what a cell says is written here,
'                   the way mxMapDataSheet>AddNewDataSheet writes the data sheet's headers
'----------------------------------------------------------
Private Sub WriteSheetLabels(ByRef oSheet As Worksheet, ByVal lRow As Long, ByVal lCol As Long, _
                             ByVal bAcross As Boolean, ByVal vKeys As Variant)

    On Error GoTo ErrH:

Dim i       As Long

    For i = LBound(vKeys) To UBound(vKeys)
        If bAcross Then
            oSheet.Cells(lRow, lCol + i - LBound(vKeys)).Value = GetText(CStr(vKeys(i)))
        Else
            oSheet.Cells(lRow + i - LBound(vKeys), lCol).Value = GetText(CStr(vKeys(i)))
        End If
    Next i

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsGroupsListSheet.WriteSheetLabels", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : The source a groups matrix was built against, settings loaded
'-- Invoked       : Me>ControlGroupsMatrix
'-- Args          : oSheet - the GMtx sheet
'-- N.B           : resolved from the full key stored at creation, never from a codename
'----------------------------------------------------------
Private Function SourceOfMatrix(ByRef oSheet As Worksheet) As mxMapSourceSheet

    On Error GoTo ErrH:

Dim sUID As String, sFolder As String, sFile As String, sCode As String

    ThisWorkbook.Maps.MapsLibraries.GetMapSourceKeyComponents _
        GMtxMeta(oSheet, ciRNG_GMTX_META_SOURCEKEY), sUID, sFolder, sFile, sCode
    Set SourceOfMatrix = New mxMapSourceSheet
    SourceOfMatrix.SetSourceSheetIdentity _
        ThisWorkbook.Maps.MapsLibraries.SheetByFullKey(sUID, sFolder, sFile, sCode)
    SourceOfMatrix.LoadMapSourceSettingsArray

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsGroupsListSheet.SourceOfMatrix", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : One metadata value of a groups matrix sheet
'-- Invoked       : Me>ControlGroupsMatrix, >GenerateGroupsListFromMatrix, >SourceOfMatrix
'-- Args          : oSheet - the GMtx sheet ; iMetaRow - one of the ciRNG_GMTX_META_* constants
'----------------------------------------------------------
Private Function GMtxMeta(ByRef oSheet As Worksheet, ByVal iMetaRow As Integer) As String
    GMtxMeta = Trim$(CStr(oSheet.Cells(ciRNG_GMTX_ROW_META_INIT + iMetaRow - 1, _
                                       ciRNG_GMTX_COL_META_VALUE).Value))
End Function

'----------------------------------------------------------
'-- Purpose       : The code space the group ids of a list belong to, when they belong to
'                   one. Empty means the groups are not a code space - the legitimate answer
'                   for serials, and for every TAGS list.
'-- Prerequisites : none (tolerant when the list declares nothing)
'-- Invoked       : the composability predicate
'-- Args          : sGrpsListCodeName - the groups list codename
'-- Returns       : the code space, or empty
'-- N.B           : mirror of Me>GroupsListKeyColumnHeader, which walks the same pair list
'                   the other way round - given a space it returns a column, given the group
'                   column this returns a space. Same cell, same malformed contract
'----------------------------------------------------------
Public Function GroupsListGroupsCodeSpace(ByVal sGrpsListCodeName As String) As String

    On Error GoTo ErrH:

Dim asPairs()   As String
Dim asPair()    As String
Dim sRaw        As String
Dim i           As Long

    sRaw = Me.GroupsListCodeSpaces(sGrpsListCodeName)
    If Len(sRaw) = 0 Then Exit Function 'undeclared : not composable, and that is not a fault

    asPairs = Split(sRaw, ThisWorkbook.PROJECTFIELDSPLITTER)
    For i = LBound(asPairs) To UBound(asPairs)
        If Len(Trim$(asPairs(i))) > 0 Then
            asPair = Split(asPairs(i), ThisWorkbook.PROJECTPAIRSPLITTER)
            If UBound(asPair) <> 1 Then _
                Err.Raise peERR_ERRHDL_CODENBR_CODESPACEMALFORMED, _
                    "mxMapsGroupsListSheet.GroupsListGroupsCodeSpace", _
                    "Malformed code-space declaration in groups list '" & sGrpsListCodeName & _
                    "' : '" & asPairs(i) & "' (expected <column header>" & _
                    ThisWorkbook.PROJECTPAIRSPLITTER & "<code space>)."
            If UCase$(Trim$(asPair(0))) = UCase$(csGLISTS_GROUPCOLHEADER) Then
                GroupsListGroupsCodeSpace = Trim$(asPair(1))
                Exit Function
            End If
        End If
    Next i

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsGroupsListSheet.GroupsListGroupsCodeSpace", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Checks a filled groups matrix before it is turned into a groups list. What
'                   it demands depends on the mode, which the guided form settled before the
'                   first row was typed : a partition assigns each sector once, tags do not
'-- Prerequisites : the sheet is a GMtx whose metadata block was written at creation
'-- Invoked       : Me>GenerateGroupsListFromMatrix ; mmodCustomRibbon>RCbControlGroupsList
'-- Args          : sGMtxCodeName - the matrix sheet ; empty = the active sheet
'                   bSilent       - True : no message, no question, the "checked" mark untouched
'-- Returns       : True when the matrix can be turned into a list
'-- N.B           : a control reports, it does not raise : every fault here is the user's to fix
'-- N.B           : the reader of the matrix ; the rules live in Me>CheckGroupsRows, shared with the
'                   control of a groups list (Me>ControlGroupsList). What stays here is what only a matrix
'                   knows : its source - the sectors of the level, the map's code width, the source's
'                   node - and the offer to file the nodeless groups
'-- N.B           : an explicit control (not silent) marks the matrix as checked when it passes - the only
'                   way to enable "Add to my library" (Me>IsCheckedGroupsSheet) - and clears the mark when
'                   it fails. A change made after a passed control does not clear it : the silent control
'                   of the generation catches the faults
'-- N.B           : a passed explicit control offers to file the groups that have no node under the
'                   source's node, in the same message
'-- N.B           : the faults come grouped, not row by row : the group definitions first, then the
'                   memberships
'----------------------------------------------------------
Public Function ControlGroupsMatrix( _
    Optional ByVal sGMtxCodeName As String = vbNullString, _
    Optional ByVal bSilent As Boolean = False) As Boolean

    On Error GoTo ErrH:

Dim oSheet      As Worksheet
Dim oLoc        As mxMapsLocalizer
Dim mxSrcSht    As mxMapSourceSheet
Dim avTable     As Variant
Dim avSectors   As Variant
Dim cDefs       As Collection
Dim cMembs      As Collection
Dim dctKnown    As gpcDictionary
Dim dctAllSct   As gpcDictionary
Dim dctGrpLbl   As gpcDictionary
Dim dctGrpNode  As gpcDictionary
Dim dctNodeless As gpcDictionary
Dim sSct        As String, sGrp As String, sLbl As String
Dim sFaults     As String
Dim lFaults     As Long
Dim sNotes      As String
Dim lNotes      As Long
Dim sMessage    As String
Dim sSrcNode    As String
Dim lMapWidth   As Long
Dim vGrp        As Variant
Dim lRows       As Long
Dim i           As Long

    If Len(sGMtxCodeName) = 0 Then
        If ActiveSheet Is Nothing Then Exit Function
        sGMtxCodeName = ActiveSheet.CodeName
    End If
    If Not ThisWorkbook.Maps.MapsSheets.IsAGroupsMatrixSheet(sGMtxCodeName) Then Exit Function
    Set oSheet = ThisWorkbook.Maps.MapsSheets.SetRequiredSheetByCodeName(ActiveWorkbook, sGMtxCodeName)
    Set oLoc = ThisWorkbook.Maps.MapsLocalizer

'---- 1/ The metadata only a matrix carries : its source. Mode, title and language are the engine's
    If Len(GMtxMeta(oSheet, ciRNG_GMTX_META_SOURCEKEY)) = 0 Then _
        AppendFault sFaults, lFaults, GetText("MBX_USRWARNG_MSG_TEXT_GMTXFAULTSOURCE")

'---- 2/ The sectors the source really holds at that level : anything else is a typo. The source also
'     gives the map's code width (for the group codes) and its node (for the groups without one)
    Set dctKnown = New gpcDictionary
    If Len(GMtxMeta(oSheet, ciRNG_GMTX_META_SOURCEKEY)) > 0 Then
        Set mxSrcSht = SourceOfMatrix(oSheet)
        avSectors = mxSrcSht.GetSourceSectorsAtLevel(CInt(Val(GMtxMeta(oSheet, ciRNG_GMTX_META_LEVEL))))
        If Not IsEmpty(avSectors) Then
            For i = LBound(avSectors, 1) To UBound(avSectors, 1)
                dctKnown(CStr(avSectors(i, 1))) = vbNullString
            Next i
        End If
        lMapWidth = mxSrcSht.GetSettingsPaddedIDLength
        sSrcNode = Trim$(mxSrcSht.GetSettingsMapTaxonomyID)
        If Len(sSrcNode) > 0 Then
            If Not ThisWorkbook.Maps.MapsTaxonomySheet.NodeExists(sSrcNode) Then sSrcNode = vbNullString
        End If
    End If

'---- 3/ The table, read into the engine's rows : a matrix row is a group definition and a membership.
'     A row with no group at all is simply not assigned : out-of-group, never a fault. Every sector is
'     judged against its code list, assigned or not
    Set cDefs = New Collection
    Set cMembs = New Collection
    Set dctAllSct = New gpcDictionary
    lRows = oSheet.UsedRange.Row + oSheet.UsedRange.Rows.Count - 1
    If lRows < ciRNG_GMTX_ROW_FIRSTDATA Then
        AppendFault sFaults, lFaults, GetText("MBX_USRWARNG_MSG_TEXT_GMTXFAULTEMPTY")
    Else
        avTable = oSheet.Range(oSheet.Cells(ciRNG_GMTX_ROW_FIRSTDATA, ciRNG_GMTX_COL_SOURCEID), _
                               oSheet.Cells(lRows, ciRNG_GMTX_COL_GRPTAXONOMYID)).Value
        For i = LBound(avTable, 1) To UBound(avTable, 1)
            sSct = Trim$(CStr(avTable(i, ciRNG_GMTX_COL_SOURCEID) & vbNullString))
            sGrp = Trim$(CStr(avTable(i, ciRNG_GMTX_COL_GRPID) & vbNullString))
            sLbl = Trim$(CStr(avTable(i, ciRNG_GMTX_COL_GRPLONGLABEL) & vbNullString))
            If Len(sSct) > 0 Then
                If Not dctAllSct.Exists(sSct) Then dctAllSct.Add sSct, vbNullString
                If Len(sGrp) > 0 Or Len(sLbl) > 0 Then
                    cDefs.Add Array(i + 1, sGrp, sLbl, _
                                    Trim$(CStr(avTable(i, ciRNG_GMTX_COL_GRPSHORTLABEL) & vbNullString)), _
                                    Trim$(CStr(avTable(i, ciRNG_GMTX_COL_GRPTAXONOMYID) & vbNullString)))
                    cMembs.Add Array(i + 1, sSct, sGrp)
                End If
            End If
        Next i
    End If

'---- 4/ The rules a matrix and a list share
    CheckGroupsRows cDefs, cMembs, dctAllSct, (lRows >= ciRNG_GMTX_ROW_FIRSTDATA), _
        UCase$(GMtxMeta(oSheet, ciRNG_GMTX_META_MODE)), GMtxMeta(oSheet, ciRNG_GMTX_META_TITLE), _
        GMtxMeta(oSheet, ciRNG_GMTX_META_LANGUAGE), _
        GMtxMeta(oSheet, ciRNG_GMTX_META_CODESPACE), "MBX_USRWARNG_MSG_TEXT_GMTXFAULTLEVELSPACE", _
        GMtxMeta(oSheet, ciRNG_GMTX_META_GRPCODESPACE), dctKnown, lMapWidth, _
        sFaults, lFaults, sNotes, lNotes, dctGrpLbl, dctGrpNode

    ControlGroupsMatrix = (lFaults = 0)

    If bSilent Then Exit Function

'---- The mark : only an explicit control enables "Add to my library"
    If ControlGroupsMatrix Then
        csCheckedGroupsMatrixKey = CheckedSheetKey(oSheet)
    Else
        csCheckedGroupsMatrixKey = vbNullString
    End If

'---- The report
    If lNotes > 0 Then
        If lNotes > clMAX_MATRIX_NOTES Then _
            sNotes = sNotes & vbNewLine & oLoc.GetTextWith("MBX_USRWARNG_MSG_TEXT_GMTXMORE", lNotes - clMAX_MATRIX_NOTES)
        sNotes = vbNewLine & vbNewLine & GetText("MBX_USRWARNG_MSG_TEXT_GROUPSMATRIXRETIREDCODES") & sNotes
    End If

    If ControlGroupsMatrix Then
        sMessage = GetText("MBX_USRINFOS_MSG_TEXT_GROUPSMATRIXVALID") & sNotes

    '-- the groups with no node : offered the source's, in the same message
        Set dctNodeless = New gpcDictionary
        For Each vGrp In dctGrpLbl.Keys
            If Not dctGrpNode.Exists(CStr(vGrp)) Then dctNodeless.Add CStr(vGrp), Empty
        Next vGrp
        If dctNodeless.Count > 0 And Len(sSrcNode) > 0 Then
            If MsgBox(sMessage & vbNewLine & vbNewLine & _
                      oLoc.GetTextWith("MBX_USRINFOS_MSG_TEXT_GMTXNODELESSQUESTION", dctNodeless.Count, _
                          ThisWorkbook.Maps.MapsTaxonomySheet.GetNodeLabel(sSrcNode), sSrcNode), _
                      vbYesNo + vbQuestion) = vbYes Then _
                FileNodelessGroups oSheet, avTable, dctNodeless, sSrcNode
        Else
            MsgBox sMessage, IIf(lNotes > 0, vbExclamation, vbInformation)
        End If
    Else
        If lFaults > clMAX_MATRIX_FAULTS Then _
            sFaults = sFaults & vbNewLine & oLoc.GetTextWith("MBX_USRWARNG_MSG_TEXT_GMTXMORE", lFaults - clMAX_MATRIX_FAULTS)
        MsgBox GetText("MBX_USRWARNG_MSG_TEXT_GROUPSMATRIXFAULTS") & vbNewLine & sFaults & sNotes, vbExclamation
    End If

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsGroupsListSheet.ControlGroupsMatrix", Err.Description, Erl

End Function


'----------------------------------------------------------
'-- Purpose       : Judges one code of a matrix against the code list of its space : a code the list never
'                   held becomes a fault line, a retired code a note line (reported, not blocking)
'-- Prerequisites : the space has a code list (HasCodeList) : CodeStatus raises otherwise
'-- Invoked       : Me>CheckGroupsRows
'-- Args          : sCodeSpace - the space ; sCode - the code ; bGroup - True : a group code, False : a sector
'                   sFaults, lFaults - the faults, appended to and counted (Me>AppendFault caps them)
'                   sNotes, lNotes   - the notes, appended to and counted, the lines past
'                   clMAX_MATRIX_NOTES being counted but not written (a MsgBox is short)
'-- N.B           : the messages are localized templates : one key per case, never a key composed at run
'                   time - the audits of the keys read the literals
'----------------------------------------------------------
Private Sub AppendCodeListVerdict( _
    ByVal sCodeSpace As String, _
    ByVal sCode As String, _
    ByVal bGroup As Boolean, _
    ByRef sFaults As String, _
    ByRef lFaults As Long, _
    ByRef sNotes As String, _
    ByRef lNotes As Long)

    On Error GoTo ErrH:

Dim oLoc As mxMapsLocalizer

    Set oLoc = ThisWorkbook.Maps.MapsLocalizer
    With ThisWorkbook.Maps.MapsCodeListsSheet
        Select Case .CodeStatus(sCodeSpace, sCode)
            Case peFCT_CDLIST_CODESTATUS_UNKNOWN
                If bGroup Then
                    AppendFault sFaults, lFaults, oLoc.GetTextWith("MBX_USRWARNG_MSG_TEXT_GMTXFAULTGROUPNOTINLIST", sCode, sCodeSpace)
                Else
                    AppendFault sFaults, lFaults, oLoc.GetTextWith("MBX_USRWARNG_MSG_TEXT_GMTXFAULTSECTORNOTINLIST", sCode, sCodeSpace)
                End If
            Case peFCT_CDLIST_CODESTATUS_RETIRED
                lNotes = lNotes + 1
                If lNotes <= clMAX_MATRIX_NOTES Then
                    If bGroup Then
                        sNotes = sNotes & vbNewLine & oLoc.GetTextWith("MBX_USRWARNG_MSG_TEXT_GMTXNOTEGROUPRETIRED", _
                                                                     sCode, sCodeSpace, .GetCodeValidTo(sCodeSpace, sCode))
                    Else
                        sNotes = sNotes & vbNewLine & oLoc.GetTextWith("MBX_USRWARNG_MSG_TEXT_GMTXNOTESECTORRETIRED", _
                                                                     sCode, sCodeSpace, .GetCodeValidTo(sCodeSpace, sCode))
                    End If
                End If
        End Select
    End With

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsGroupsListSheet.AppendCodeListVerdict", Err.Description, Erl

End Sub


'----------------------------------------------------------
'-- Purpose       : Counts one fault of a matrix control, and writes it while under the cap
'-- Prerequisites : none
'-- Invoked       : Me>AppendCodeListVerdict, >CheckGroupsRows, >ControlGroupsMatrix, >ReadGroupsListRows
'-- Args          : sFaults - the faults written, appended to ; lFaults - the faults counted
'                   sFault  - the fault line, localized
'-- N.B           : the lines past clMAX_MATRIX_FAULTS are counted, not written : a long matrix typed in
'                   lower case would otherwise overflow the MsgBox
'----------------------------------------------------------
Private Sub AppendFault(ByRef sFaults As String, ByRef lFaults As Long, ByVal sFault As String)
    lFaults = lFaults + 1
    If lFaults <= clMAX_MATRIX_FAULTS Then sFaults = sFaults & vbNewLine & sFault
End Sub

'----------------------------------------------------------
'-- Purpose       : Files the groups that have no taxonomy node under a node : written in column F on
'                   every row of those groups, the other rows left as they are
'-- Prerequisites : avTable is the matrix table as ControlGroupsMatrix read it, from row
'                   ciRNG_GMTX_ROW_FIRSTDATA, columns A to F
'-- Invoked       : Me>ControlGroupsMatrix
'-- Args          : oSheet - the matrix ; avTable - its table ; dctNodeless - the groups to file ;
'                   sNode - the node
'----------------------------------------------------------
Private Sub FileNodelessGroups(ByRef oSheet As Worksheet, ByRef avTable As Variant, _
                               ByVal dctNodeless As gpcDictionary, ByVal sNode As String)

    On Error GoTo ErrH:

Dim avNodes()   As Variant
Dim sGrp        As String
Dim lCount      As Long, i As Long

    lCount = UBound(avTable, 1) - LBound(avTable, 1) + 1
    ReDim avNodes(1 To lCount, 1 To 1)
    For i = LBound(avTable, 1) To UBound(avTable, 1)
        sGrp = Trim$(CStr(avTable(i, ciRNG_GMTX_COL_GRPID) & vbNullString))
        If dctNodeless.Exists(sGrp) Then
            avNodes(i - LBound(avTable, 1) + 1, 1) = sNode
        Else
            avNodes(i - LBound(avTable, 1) + 1, 1) = avTable(i, ciRNG_GMTX_COL_GRPTAXONOMYID)
        End If
    Next i
    oSheet.Cells(ciRNG_GMTX_ROW_FIRSTDATA, ciRNG_GMTX_COL_GRPTAXONOMYID).Resize(lCount, 1).Value = avNodes

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsGroupsListSheet.FileNodelessGroups", Err.Description, Erl

End Sub


'----------------------------------------------------------
'-- Purpose       : The level-1 sectors of the map source declaring a given code space, as a set of
'                   upper-cased IDs.
'-- Prerequisites : the maps index resolves
'-- Invoked       : Me>CheckGroupsRows
'-- Args          : sCodeSpace - the code space to look for
'-- Returns       : the sectors as a gpcDictionary, nothing when no map source declares it
'-- N.B           : Nothing is not a fault : a list may name the space of a parent source that is still to
'                   be built, and that is the normal order of a composition
'-- N.B           : the first matching source answers. Several may declare the same space - two
'                   projections of one territory - and their level-1 sectors are then the same set. Should
'                   they ever differ, this control would flag the difference rather than hide it, which is
'                   the safe direction
'----------------------------------------------------------
Private Function SectorsOfCodeSpaceLevel1(ByVal sCodeSpace As String) As gpcDictionary

    On Error GoTo ErrH:

Dim dctFilter   As gpcDictionary
Dim cValues   As Collection
Dim cKeys     As Collection
Dim mxSrcSht    As mxMapSourceSheet
Dim avSectors   As Variant
Dim sUID        As String, sFolder As String, sFile As String, sCode As String
Dim i           As Long

    Set cValues = New Collection
    cValues.Add sCodeSpace
    Set dctFilter = New gpcDictionary
    ThisWorkbook.Maps.MapsSourcesSearch.SetAttributeFilter dctFilter, peFCT_MSINDX_ATTRIBT_CODESPACE1, cValues
    Set cKeys = ThisWorkbook.Maps.MapsSourcesSearch.SourceKeysMatchingFilter(dctFilter)
    If cKeys.Count = 0 Then Exit Function

    ThisWorkbook.Maps.MapsLibraries.GetMapSourceKeyComponents _
        CStr(cKeys(1)), sUID, sFolder, sFile, sCode
    Set mxSrcSht = New mxMapSourceSheet
    mxSrcSht.SetSourceSheetIdentity _
        ThisWorkbook.Maps.MapsLibraries.SheetByFullKey(sUID, sFolder, sFile, sCode)
    mxSrcSht.LoadMapSourceSettingsArray

    avSectors = mxSrcSht.GetSourceSectorsAtLevel(1)
    If fmodArraysFunctions.IsArrayEmpty(avSectors) Then Exit Function

    '-- column 1 carries the SourceID, which the source stores unpadded - the padding lives on
    '   the ParentedID and the GroupedID only. Nothing to strip here
    '-- filled in a local, handed over at the end : a function's own name is not an object
    '   variable, and indexing it reads as a recursive call - error 449, argument missing
    Dim dctOut As gpcDictionary
    Set dctOut = New gpcDictionary
    For i = LBound(avSectors, 1) To UBound(avSectors, 1)
        dctOut(UCase$(Trim$(CStr(avSectors(i, 1))))) = vbNullString
    Next i

    Set SectorsOfCodeSpaceLevel1 = dctOut
    
    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsGroupsListSheet.SectorsOfCodeSpaceLevel1", Err.Description, Erl

End Function


'----------------------------------------------------------
'-- Purpose       : Wrapper for ThisWorkbook.Maps.MapsLocalizer.GetText function
'-- Prerequisites : None
'-- Invoked       : Me>ControlGroupsMatrix, >GenerateGroupsListFromMatrix
'-- Args          : text ID
'-- Returns       : localized text
'----------------------------------------------------------

Private Function GetText(ByVal sText As String) As String
    
    GetText = ThisWorkbook.Maps.MapsLocalizer.GetText(sText)
    
End Function

