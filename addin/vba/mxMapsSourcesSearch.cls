VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "mxMapsSourcesSearch"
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
' Class name    : mxMapsSourcesSearch
' Hierarchy     : ThisWorkbook > mxMaps > mxMapsSourcesSearch
' Purpose       : Builds the catalogue's search index : one row per map source, one list per
'                 searchable attribute, so that browsing never reads a source row
'                 Built lazily on first use, cached for the session, dropped by Invalidate
' Depends on    : mxMaps, mxMapsLibraries, mxMapSourceSheet, gpcTable, gpcSortableList, gpcDictionary, fmodArraysFunctions
'
'------------------------------------------------------------------------------


'--------------------------------------
' Enumerations
'--------------------------------------
' Public  Enum peFCT_MSINDX_ATTRIBTS                                                        : the searchable attributes of a map source
'--------------------------------------

'--------------------------------------
' Properties
'--------------------------------------
' SourcesIndex                              gpcTable                            Read-Only   : the index itself, built on first read
' Generation                                Long                                Read-Only   : bumped by every Invalidate : lets the derived caches detect staleness
'--------------------------------------

'--------------------------------------
' Methods
'--------------------------------------
' === Index ===
' Public  EnsureIndexBuilt                  (Optional ByVal sWaitMessage As String = "")    : builds the index if it is not built yet
' Private BuildSourcesIndex                 ()                                              : (re)builds the index, one range read per source
' Private JoinedCodeSpaces                  (ByVal cSpaces As Collection) As String         : the index value of a source's spaces, "A|B|C"
' Public  Invalidate                        ()                                              : drops the index - source edit, availability, libraries, language
'
' === Attributes and filter ===
' Public  SetAttributeFilter                (ByRef dctFilter As gpcDictionary, _
'                                            ByVal eAttribute As peFCT_MSINDX_ATTRIBTS, _
'                                            ByRef cValues As Collection)                   : sets - or clears - the accepted values of one attribute
' Public  GetAttributeFilter                (ByRef dctFilter As gpcDictionary, _
'                                            ByVal eAttribute As peFCT_MSINDX_ATTRIBTS) _
'                                                                             As Collection : the accepted values of one attribute in a filter
' Public  CopyFilter                        (ByRef dctFilter As gpcDictionary) _
'                                                                          As gpcDictionary : a copy of a filter, to widen or narrow without touching it
' Private GetAttributeListKey               (ByVal eAttribute As peFCT_MSINDX_ATTRIBTS) _
'                                                                                 As String : the gpcTable list ID behind an attribute
' Private BooleanAttributeValue             (ByVal bValue As Boolean) As String             : the locale-invariant token of a boolean attribute
'
' === Search ===
' Public  SourceKeysMatchingFilter          (Optional ByRef dctFilter As gpcDictionary, _
'                                            Optional ByVal eIgnoredAttribute As peFCT_MSINDX_ATTRIBTS, _
'                                            Optional ByVal bOnlyAvailable As Boolean) _
'                                                                             As Collection : the source keys matching a filter - the intersection
' Private NarrowKeys                        (ByVal colKeys As Collection, _
'                                            ByVal eAttribute As peFCT_MSINDX_ATTRIBTS, _
'                                            ByVal dctAccepted As gpcDictionary) _
'                                                                             As Collection : the keys whose value on one attribute is accepted
' Private NarrowKeysByCodeSpace             (ByVal cKeys As Collection, _
'                                            ByVal dctAccepted As gpcDictionary) _
'                                                                             As Collection : the code-space pass : one of the source's spaces (any level) accepted and source on the tick's line of descent
' Public  ReachableValues                   (ByVal eAttribute As peFCT_MSINDX_ATTRIBTS, _
'                                            Optional ByRef dctFilter As gpcDictionary) _
'                                                                             As Collection : values of an attribute still reachable - feeds a selector
' Public  ReachableCodeSpaceNodes           (Optional ByRef dctFilter As gpcDictionary) _
'                                                                          As gpcDictionary : reachable code space (any level), sorted -> the taxonomy nodes of the sources carrying it
' Public  CodeSpaceTick                     (ByVal sCodeSpace As String, _
'                                            ByVal sTerritory As String) As String          : the filter value of a code-space tick, "<space>" or "<space>@<territory>"

' Public  ValueOf                           (ByVal sSourceKey As String, _
'                                            ByVal eAttribute As peFCT_MSINDX_ATTRIBTS) _
'                                                                                 As String : one value, tolerant : "" when the row is unknown
'--------------------------------------

Option Explicit

'----- Class variables
Private coSourcesIndex              As gpcTable
Private clGeneration                As Long     ' bumped by every Invalidate, read by the derived caches

'---- Class constants
'-- Attribute list IDs
Private Const csATTRIB_LABEL        As String = "Label"
Private Const csATTRIB_LIBRARY      As String = "Library"
Private Const csATTRIB_TAXONOMY     As String = "Taxonomy"
Private Const csATTRIB_CODESPACE1   As String = "CodeSpace1"
Private Const csATTRIB_CODESPACES   As String = "CodeSpaces"
Private Const csATTRIB_PROJECTION   As String = "Projection"
Private Const csATTRIB_GEOCODING    As String = "Geocoding"
Private Const csATTRIB_LEVELS       As String = "Levels"
Private Const csATTRIB_SECTORS      As String = "Sectors"
Private Const csATTRIB_AVAILABLE    As String = "Available"
Private Const csATTRIB_DISPLAYNODE  As String = "DisplayNode"
Private Const csATTRIB_SOURCE       As String = "Source"
'-- The code-space tick : "<space>@<territory>" (CodeSpaceTick). "@" is in no code space nor taxonomy
'   node ID
Private Const csCODESPACE_TICK_SEPARATOR As String = "@"

'----------------------------------------------------------
' Public enumerations
'----------------------------------------------------------

'-- The map sources searchable atttributes
Public Enum peFCT_MSINDX_ATTRIBTS
    peFCT_MSINDX_ATTRIBT_LABEL = 1 '1-based so that 0 is never a valid attribute
    peFCT_MSINDX_ATTRIBT_LIBRARY
    peFCT_MSINDX_ATTRIBT_TAXONOMY
    peFCT_MSINDX_ATTRIBT_CODESPACE1
    peFCT_MSINDX_ATTRIBT_CODESPACES
    peFCT_MSINDX_ATTRIBT_PROJECTION
    peFCT_MSINDX_ATTRIBT_GEOCODING
    peFCT_MSINDX_ATTRIBT_LEVELS
    peFCT_MSINDX_ATTRIBT_SECTORS
    peFCT_MSINDX_ATTRIBT_AVAILABLE
    peFCT_MSINDX_ATTRIBT_DISPLAYNODE
    peFCT_MSINDX_ATTRIBT_SOURCE
End Enum


'----------------------------------------------------------
' Properties
'----------------------------------------------------------

''''''''''''''
' SourcesIndex
''''''''''''''
Private Property Get SourcesIndex() As gpcTable

    On Error GoTo ErrH:

'---- Silent : a lazy fill-in must never show the wait window. This getter is reached from inside
'     modal userforms (ufMapsInfos, ufAddNewGroupsMatrix), and MSForms refuses a modeless form
'     while a modal one is displayed (#401). The window belongs to EnsureIndexBuilt, which
'     mxMaps>ProcessNewMap calls before any form is loaded
    If coSourcesIndex Is Nothing Then BuildSourcesIndex
    Set SourcesIndex = coSourcesIndex

    Exit Property

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsSourcesSearch.SourcesIndex", Err.Description, Erl

End Property

''''''''''''''
' Generation
''''''''''''''
'-- Bumped by every Invalidate. A cache derived from the sources index - the taxonomy coverage -
'   compares it with the value it was built on and rebuilds when it moved : invalidating the
'   search is enough, and nobody has to invalidate the derived caches by hand
Public Property Get Generation() As Long
    Generation = clGeneration
End Property


'----------------------------------------------------------
' Methods
'----------------------------------------------------------

'--------------------------
' Index
'--------------------------

'----------------------------------------------------------
'-- Purpose       : Builds the sources index if it is not built yet, framed by a wait window when
'                   the caller asks for one
'-- Prerequisites : none
'-- Invoked       : mxMaps>ProcessNewMap
'-- Args          : sWaitMessage - text of the wait window framing the build ; empty = no window
'-- N.B           : the window is shown only when a build actually runs, so the caller can pass
'                   its message every time without the window flashing once the index is cached.
'                   Pass one only from a point where no modal form is displayed : the wait window is modeless (#401)
'----------------------------------------------------------
Public Sub EnsureIndexBuilt(Optional ByVal sWaitMessage As String = "")

    On Error GoTo ErrH:

Dim bShown As Boolean

    If Not coSourcesIndex Is Nothing Then Exit Sub

    If Len(sWaitMessage) > 0 Then
        ThisWorkbook.Maps.ShowOperationMessage sWaitMessage
        bShown = True
    End If

    BuildSourcesIndex

    If bShown Then ThisWorkbook.Maps.CloseOperationMessage

    Exit Sub

ErrH:
    Dim lErrN As Long, sErrSrc As String, sErrDesc As String, lErrLine As Long
    lErrN = Err.Number: sErrSrc = Err.Source: sErrDesc = Err.Description: lErrLine = Erl
    On Error Resume Next
    If bShown Then ThisWorkbook.Maps.CloseOperationMessage
    On Error GoTo 0
    fmodErrors_RaiseError lErrN, sErrSrc, "mxMapsSourcesSearch.EnsureIndexBuilt", sErrDesc, lErrLine

End Sub

'----------------------------------------------------------
'-- Purpose       : (Re)builds the search index : one row per map source, one list per attribute
'-- Prerequisites : none
'-- Invoked       : Me>EnsureIndexBuilt, >SourcesIndex
'-- Args          : none
'-- N.B           : one range read per source (LoadMapSourceSettingsArray) ; every value then comes from
'                   that array. The libraries must be open : the index never opens them, ufMapsInfos has
'                   already done it in its UserForm_Activate
'----------------------------------------------------------
Private Sub BuildSourcesIndex()

    On Error GoTo ErrH:

Dim oSheets     As Collection
Dim oSheet      As Worksheet
Dim mxSrcSht    As mxMapSourceSheet
Dim oTaxonomy   As mxMapsTaxonomySheet
Dim sKey        As String
Dim sHolder     As String

'---- Initializes map source sheets index by attributes
    Set coSourcesIndex = New gpcTable
    With coSourcesIndex
        .AddNewList csATTRIB_LABEL
        .AddNewList csATTRIB_LIBRARY
        .AddNewList csATTRIB_TAXONOMY
        .AddNewList csATTRIB_CODESPACE1
        .AddNewList csATTRIB_CODESPACES
        .AddNewList csATTRIB_PROJECTION
        .AddNewList csATTRIB_GEOCODING
        .AddNewList csATTRIB_LEVELS
        .AddNewList csATTRIB_SECTORS
        .AddNewList csATTRIB_AVAILABLE
        .AddNewList csATTRIB_DISPLAYNODE
        .AddNewList csATTRIB_SOURCE
    End With

'---- Loops across map source sheets in librairies
    Set mxSrcSht = New mxMapSourceSheet
    Set oTaxonomy = ThisWorkbook.Maps.MapsTaxonomySheet
    
    Set oSheets = ThisWorkbook.Maps.MapsLibraries.SheetsOfTypeAcrossLibraries( _
                        peOBJ_MTYPES_SHTTYPE_MAPSOURCE)
    For Each oSheet In oSheets

    '-- the sheet is pinned, not resolved from its codename : two libraries may carry the
    '   same one, and re-resolving answers the first every time
        mxSrcSht.SetSourceSheetIdentity oSheet
        
    '-- Loads map source settings
        mxSrcSht.LoadMapSourceSettingsArray

    '-- defines the key identifying a map source sheet
        sKey = ThisWorkbook.Maps.MapsLibraries.MakeMapSourceKey(oSheet)
    
    '-- holder workbook, extension dropped : it is a label, not a path
        sHolder = oSheet.Parent.Name
        If InStrRev(sHolder, ".") > 1 Then sHolder = Left$(sHolder, InStrRev(sHolder, ".") - 1)

    '-- Stores map source sheet attributes in the index
        With coSourcesIndex
            .AddToList csATTRIB_LABEL, sKey, mxSrcSht.GetSettingsMapLabel
            .AddToList csATTRIB_LIBRARY, sKey, sHolder
            .AddToList csATTRIB_TAXONOMY, sKey, mxSrcSht.GetSettingsMapTaxonomyID
            .AddToList csATTRIB_CODESPACE1, sKey, mxSrcSht.GetSettingsCodeSpaceOfLevel(1)
            .AddToList csATTRIB_CODESPACES, sKey, JoinedCodeSpaces(mxSrcSht.GetSettingsDeclaredCodeSpaces)
        '-- the projection code, never GetSettingsProjectionType : that one answers a localized
        '   label, which would tie the attribute to the interface language and make any grouping
        '   by conserved property impossible. The panel resolves the label at display time
            .AddToList csATTRIB_PROJECTION, sKey, CStr(mxSrcSht.GetSettingsProjectionCode)
        '-- BooleanAttributeValue, never CStr : the latter is locale-aware on a Boolean
            .AddToList csATTRIB_GEOCODING, sKey, BooleanAttributeValue(mxSrcSht.GetSettingsGeocodingIsAvailable)
            .AddToList csATTRIB_LEVELS, sKey, mxSrcSht.GetSettingsSourceLevels
            .AddToList csATTRIB_SECTORS, sKey, CStr(mxSrcSht.GetSettingsSectorsCount)
            .AddToList csATTRIB_AVAILABLE, sKey, BooleanAttributeValue(mxSrcSht.GetSettingsIsAvailableForDrawing)
        '-- the display node, resolved once here : the taxonomy filters on a value like any other attribute.
        '   Untagged sources fold into the "other maps" class, countries into their sub-region
            .AddToList csATTRIB_DISPLAYNODE, sKey, _
                oTaxonomy.GetDisplayNodeID(oTaxonomy.GetSourceNodeID(mxSrcSht.GetSettingsMapTaxonomyID))
            .AddToList csATTRIB_SOURCE, sKey, mxSrcSht.GetSettingsMapCreditSourceLabel
        End With

    Next oSheet

    Exit Sub

ErrH:
    Dim lErrN As Long, sErrSrc As String, sErrDesc As String, lErrLine As Long
    lErrN = Err.Number: sErrSrc = Err.Source: sErrDesc = Err.Description: lErrLine = Erl
    On Error Resume Next
'---- a half-built index must never be served : dropping it means the next reader rebuilds
    Set coSourcesIndex = Nothing
    On Error GoTo 0
    fmodErrors_RaiseError lErrN, sErrSrc, "mxMapsSourcesSearch.BuildSourcesIndex", sErrDesc, lErrLine

End Sub

'----------------------------------------------------------
'-- Purpose       : The index value of a source's code spaces : its declared spaces, PROJECTFIELDSPLITTER
'                   between them
'-- Prerequisites : none
'-- Invoked       : Me>BuildSourcesIndex
'-- Args          : cSpaces - the spaces (mxMapSourceSheet>GetSettingsDeclaredCodeSpaces)
'-- Returns       : "EU-NUTS-2024-L0|EU-NUTS-2024-L1|..." ; "" when none
'-- N.B           : stored joined, split back by NarrowKeysByCodeSpace and ReachableCodeSpaceNodes : a gpcTable
'                   cell holds one value
'----------------------------------------------------------
Private Function JoinedCodeSpaces(ByVal cSpaces As Collection) As String

    On Error GoTo ErrH:

Dim vSpace As Variant

    For Each vSpace In cSpaces
        If Len(JoinedCodeSpaces) > 0 Then JoinedCodeSpaces = JoinedCodeSpaces & ThisWorkbook.PROJECTFIELDSPLITTER
        JoinedCodeSpaces = JoinedCodeSpaces & CStr(vSpace)
    Next vSpace

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsSourcesSearch.JoinedCodeSpaces", Err.Description, Erl

End Function


'----------------------------------------------------------
'-- Purpose       : Drops the cached index
'-- Prerequisites : none
'-- Invoked       : mmodCustomRibbon>RCbMxLanguage ; mxMapsGroupsListSheet>SaveGroupsListCopy ;
'                   mxMapsLibraries>Refresh ; mxMapSourceSheet>FinalizeMapSource ;
'                   ufMapsInfos>UserForm_QueryClose
'-- Args          : none
'-- N.B           : the invalidator, and the only one. A cache whose invalidators are not named
'                   is a family of bugs this project has already paid for
'----------------------------------------------------------
Public Sub Invalidate()
    Set coSourcesIndex = Nothing
    clGeneration = clGeneration + 1
End Sub


'--------------------------
' Attributes and filter
'--------------------------

'----------------------------------------------------------
'-- Purpose       : Sets - or clears - the accepted values of one attribute in a filter
'-- Prerequisites : none : a Nothing filter is created on the spot (ByRef)
'-- Invoked       : mxMapsGroupsListSheet>SectorsOfCodeSpaceLevel1 ; ufMapsInfos (10 procedures)
'-- Args          : dctFilter  - the filter, modified in place
'                   eAttribute - the attribute
'                   cValues    - the accepted values ; Nothing or empty clears the constraint
'-- N.B           : values are stored as a set keyed by the value itself : membership is then a
'                   hash lookup, and the panel may hand over duplicates without harm
'----------------------------------------------------------
Public Sub SetAttributeFilter( _
    ByRef dctFilter As gpcDictionary, _
    ByVal eAttribute As peFCT_MSINDX_ATTRIBTS, _
    ByRef cValues As Collection)

    On Error GoTo ErrH:

Dim dctSet  As gpcDictionary
Dim vValue  As Variant

    If dctFilter Is Nothing Then Set dctFilter = New gpcDictionary

    If cValues Is Nothing Then
        If dctFilter.Exists(CStr(eAttribute)) Then dctFilter.Remove CStr(eAttribute)
        Exit Sub
    End If

    Set dctSet = New gpcDictionary
    For Each vValue In cValues
        dctSet(CStr(vValue)) = vbNullString
    Next
    Set dctFilter.Item(CStr(eAttribute)) = dctSet

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsSourcesSearch.SetAttributeFilter", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : The accepted values of one attribute in a filter ; the counterpart of SetAttributeFilter
'-- Prerequisites : none
'-- Invoked       : ufMapsInfos>PopulateCodeSpaceTree, >PopulateLibraryTree,
'                   >PopulateProjectionTree, >PopulateSourceTree, >RefreshSourcesList,
'                   >SelectorScopeFilter
'-- Args          : dctFilter  - the filter ;
'                   eAttribute - the attrbute
'-- Returns       : a Collection of String ; empty when that attribute constrains nothing
'----------------------------------------------------------
Public Function GetAttributeFilter( _
    ByRef dctFilter As gpcDictionary, _
    ByVal eAttribute As peFCT_MSINDX_ATTRIBTS) As Collection

    On Error GoTo ErrH:

Dim dctSet As gpcDictionary
Dim vValue As Variant

    Set GetAttributeFilter = New Collection
    If dctFilter Is Nothing Then Exit Function
    If Not dctFilter.Exists(CStr(eAttribute)) Then Exit Function

    Set dctSet = dctFilter(CStr(eAttribute))
    If dctSet Is Nothing Then Exit Function

    For Each vValue In dctSet.Keys
        GetAttributeFilter.Add CStr(vValue)
    Next

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsSourcesSearch.GetAttributeFilter", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : A copy of a filter, to widen or narrow without touching the original
'-- Prerequisites : none
'-- Invoked       : ufMapsInfos>SelectorScopeFilter
'-- Args          : dctFilter - the filter ; Nothing gives an empty filter, which constrains nothing
'-- Returns       : a new filter holding the same attributes and the same accepted values
'-- N.B           : shallow - both filters share their value sets. Safe, because SetAttributeFilter
'                   never edits a set in place : it replaces it, so a change made on the copy
'                   never reaches the original
'-- N.B           : walks the filter's own entries, not the enumeration : an attribute added to
'                   peFCT_MSINDX_ATTRIBTS is copied without anyone remembering this procedure
'----------------------------------------------------------
Public Function CopyFilter(ByRef dctFilter As gpcDictionary) As gpcDictionary

    On Error GoTo ErrH:

Dim dctOut      As gpcDictionary
Dim vAttribute  As Variant

    Set dctOut = New gpcDictionary

    If Not dctFilter Is Nothing Then
        For Each vAttribute In dctFilter.Keys
            Set dctOut.Item(vAttribute) = dctFilter.Item(vAttribute)
        Next
    End If

    Set CopyFilter = dctOut

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsSourcesSearch.CopyFilter", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : The gpcTable list ID behind an attribute
'-- Prerequisites : none
'-- Invoked       : Me>NarrowKeys, >ReachableValues, >ValueOf
'-- Args          : eAttribute - the attribute
'-- Returns       : the list ID, "" for an unknown attribute
'----------------------------------------------------------
Private Function GetAttributeListKey(ByVal eAttribute As peFCT_MSINDX_ATTRIBTS) As String

    Select Case eAttribute
        Case peFCT_MSINDX_ATTRIBT_LABEL:       GetAttributeListKey = csATTRIB_LABEL
        Case peFCT_MSINDX_ATTRIBT_LIBRARY:     GetAttributeListKey = csATTRIB_LIBRARY
        Case peFCT_MSINDX_ATTRIBT_TAXONOMY:    GetAttributeListKey = csATTRIB_TAXONOMY
        Case peFCT_MSINDX_ATTRIBT_CODESPACE1:  GetAttributeListKey = csATTRIB_CODESPACE1
        Case peFCT_MSINDX_ATTRIBT_CODESPACES:  GetAttributeListKey = csATTRIB_CODESPACES
        Case peFCT_MSINDX_ATTRIBT_PROJECTION:  GetAttributeListKey = csATTRIB_PROJECTION
        Case peFCT_MSINDX_ATTRIBT_GEOCODING:   GetAttributeListKey = csATTRIB_GEOCODING
        Case peFCT_MSINDX_ATTRIBT_LEVELS:      GetAttributeListKey = csATTRIB_LEVELS
        Case peFCT_MSINDX_ATTRIBT_SECTORS:     GetAttributeListKey = csATTRIB_SECTORS
        Case peFCT_MSINDX_ATTRIBT_AVAILABLE:   GetAttributeListKey = csATTRIB_AVAILABLE
        Case peFCT_MSINDX_ATTRIBT_DISPLAYNODE: GetAttributeListKey = csATTRIB_DISPLAYNODE
        Case peFCT_MSINDX_ATTRIBT_SOURCE:      GetAttributeListKey = csATTRIB_SOURCE
    End Select

End Function

'----------------------------------------------------------
'-- Purpose       : The locale-invariant token of a boolean attribute
'-- Prerequisites : none
'-- Invoked       : Me>BuildSourcesIndex, >SourceKeysMatchingFilter
'-- Args          : bValue - the boolean
'-- Returns       : "1" or "0"
'-- N.B           : CStr on a Boolean is locae-aware - it answered "Vrai" in a french-localized excel version.
'                   Storing that ties the attribute to the machine's language, and a
'                   filter value written "True" in code then matches nothing, solently. Every
'                   writer and every reader of a boolean attribute goes through here, which is the
'                   only way the two cannot drift apart
'----------------------------------------------------------
Private Function BooleanAttributeValue(ByVal bValue As Boolean) As String
    BooleanAttributeValue = IIf(bValue, "1", "0")
End Function


'--------------------------
' Search
'--------------------------

'----------------------------------------------------------
'-- Purpose       : The source keys matching a filter - The intersection the panel lists
'                   Attributes are intersected over the rows : a combination no source carries simply yields nothing to list
'-- Prerequisites : none - builds the index if it is not there
'-- Invoked       : Me>ReachableValues ; mxMaps>GetAvailableMapSourceGroups,
'                   >GetAvailableMapSources, >GetAvailableMapSourcesTaxonomyIDs ;
'                   mxMapsGroupsListSheet>SectorsOfCodeSpaceLevel1 ;
'                   mxMapsTaxonomyCoverage>BuildSourcesGroups
'-- Args          : dctFilter           - the filter ; Nothing or empty = every source
'                   eIgnoredAttribute   - one attribute dropped from the filter (0 = drop none)
'                   bOnlyAvailable      - True keeps the drawable sources only
'-- Returns       : a Collection of composite source keys, in index order - sorting is the
'                   reader's job : the panel sorts by label, another caller may not
'----------------------------------------------------------
Public Function SourceKeysMatchingFilter( _
    Optional ByRef dctFilter As gpcDictionary, _
    Optional ByVal eIgnoredAttribute As peFCT_MSINDX_ATTRIBTS = 0, _
    Optional ByVal bOnlyAvailable As Boolean = False) As Collection

    On Error GoTo ErrH:

Dim cKeep       As Collection
Dim oSList      As gpcSortableList
Dim dctAccepted As gpcDictionary
Dim bConstrains As Boolean
Dim vAttribute  As Variant
Dim vKey        As Variant

'---- every row, then narrowed. RowsHeaders is a gpcTable member : the row keys are shared by
'     every list, which is what lets one pass test one attribute and the next test another
    Set cKeep = New Collection
    For Each vKey In SourcesIndex.RowsHeaders.Keys
        cKeep.Add CStr(vKey)
    Next

    If Not dctFilter Is Nothing Then
        For Each vAttribute In dctFilter.Keys
            If CLng(vAttribute) <> eIgnoredAttribute Then
                Set dctAccepted = dctFilter(vAttribute)
                bConstrains = False
                If Not dctAccepted Is Nothing Then bConstrains = (dctAccepted.Count > 0)
                If bConstrains Then Set cKeep = NarrowKeys(cKeep, CLng(vAttribute), dctAccepted)
            End If
        Next
    End If

'---- the drawable-only shortcut : one more pass, run here rather than pinned into the caller's
'     filter. Skipped when the caller drops that very attribute
    If bOnlyAvailable And eIgnoredAttribute <> peFCT_MSINDX_ATTRIBT_AVAILABLE Then
        Set dctAccepted = New gpcDictionary
        dctAccepted(BooleanAttributeValue(True)) = vbNullString
        Set cKeep = NarrowKeys(cKeep, peFCT_MSINDX_ATTRIBT_AVAILABLE, dctAccepted)
    End If

    Set SourceKeysMatchingFilter = cKeep

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsSourcesSearch.SourceKeysMatchingFilter", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : The keys, among those still in play, whose value on one attribute belongs to an
'                   accepted set - one narrowing pass of MatchingKeys
'-- Prerequisites : the sources table is built
'-- Invoked       : Me>SourceKeysMatchingFilter
'-- Args          : cKeys       - the keys still in play
'                   eAttribute  - the attribute tested
'                   dctAccepted - the accepted values, a set keyed by the value itself
'-- Returns       : a new Collection, a subset of cKeys in the same order
'-- N.B           : the code spaces of all levels (CODESPACES) are the one attribute whose accepted
'                   values are ticks - a space, possibly scoped to a territory (CodeSpaceTick) - and whose
'                   source value is a list : they have their own pass, NarrowKeysByCodeSpace. The level-1
'                   space (CODESPACE1) stays a plain attribute - the groups-list wizard filters on it
'----------------------------------------------------------
Private Function NarrowKeys( _
    ByVal cKeys As Collection, _
    ByVal eAttribute As peFCT_MSINDX_ATTRIBTS, _
    ByVal dctAccepted As gpcDictionary) As Collection

    On Error GoTo ErrH:

Dim cOut  As Collection
Dim oList   As gpcSortableList
Dim vKey    As Variant

    If eAttribute = peFCT_MSINDX_ATTRIBT_CODESPACES Then
        Set NarrowKeys = NarrowKeysByCodeSpace(cKeys, dctAccepted)
        Exit Function
    End If

    Set oList = SourcesIndex.GetList(GetAttributeListKey(eAttribute))
    Set cOut = New Collection
    For Each vKey In cKeys
        If dctAccepted.Exists(CStr(oList.Item(CStr(vKey)) & vbNullString)) Then cOut.Add CStr(vKey)
    Next vKey
    Set NarrowKeys = cOut

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsSourcesSearch.NarrowKeys", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : The narrowing pass of the code spaces : the keys whose source carries an accepted space
'                   at any level and, when the tick names a territory, lies on that territory's line of descent
'-- Prerequisites : the sources table is built
'-- Invoked       : Me>NarrowKeys
'-- Args          : cKeys       - the keys still in play
'                   dctAccepted - the ticks, a set (CodeSpaceTick)
'-- Returns       : a new Collection, a subset of cKeys in the same order
'-- N.B           : the line of descent is the source's taxonomy node, raw : the territory itself, one of
'                   its ancestors (a map of Europe holds Bulgaria) or one of its descendants (ticking under
'                   Europe brings the maps of France). An untagged source answers only an unscoped tick
'-- N.B           : the taxonomy node is where a source is filed, not its true extent : a map of Germany
'                   that also draws its neighbours does not answer a tick under Austria
'----------------------------------------------------------
Private Function NarrowKeysByCodeSpace( _
    ByVal cKeys As Collection, _
    ByVal dctAccepted As gpcDictionary) As Collection

    On Error GoTo ErrH:

Dim cOut            As Collection
Dim oSpaces         As gpcSortableList
Dim oNodes          As gpcSortableList
Dim dctBySpace      As gpcDictionary    'accepted space -> Collection of its territories ("" = anywhere)
Dim cTerritories    As Collection
Dim vTick           As Variant, vKey As Variant, vSpace As Variant, vTerritory As Variant
Dim sSpace          As String, sTerritory As String, sNode As String
Dim lSep            As Long
Dim bMatch          As Boolean

'---- the ticks, split once : space -> the territories it is scoped to
    Set dctBySpace = New gpcDictionary
    For Each vTick In dctAccepted.Keys
        lSep = InStr(CStr(vTick), csCODESPACE_TICK_SEPARATOR)
        If lSep = 0 Then
            sSpace = CStr(vTick): sTerritory = vbNullString
        Else
            sSpace = Left$(CStr(vTick), lSep - 1)
            sTerritory = Mid$(CStr(vTick), lSep + Len(csCODESPACE_TICK_SEPARATOR))
        End If
        If Not dctBySpace.Exists(sSpace) Then dctBySpace.Add sSpace, New Collection
        Set cTerritories = dctBySpace.Item(sSpace)
        cTerritories.Add sTerritory
    Next vTick

    Set oSpaces = SourcesIndex.GetList(csATTRIB_CODESPACES)
    Set oNodes = SourcesIndex.GetList(csATTRIB_TAXONOMY)
    Set cOut = New Collection

'---- a source answers through any of its spaces, any level
    For Each vKey In cKeys
        sNode = CStr(oNodes.Item(CStr(vKey)) & vbNullString)
        bMatch = False
        For Each vSpace In Split(CStr(oSpaces.Item(CStr(vKey)) & vbNullString), ThisWorkbook.PROJECTFIELDSPLITTER)
            If dctBySpace.Exists(CStr(vSpace)) Then
                For Each vTerritory In dctBySpace.Item(CStr(vSpace))
                    If Len(CStr(vTerritory)) = 0 Then
                        bMatch = True
                    ElseIf ThisWorkbook.Maps.MapsTaxonomySheet.AreOnSameLineage(sNode, CStr(vTerritory)) Then
                        bMatch = True
                    End If
                    If bMatch Then Exit For
                Next vTerritory
            End If
            If bMatch Then Exit For
        Next vSpace
        If bMatch Then cOut.Add CStr(vKey)
    Next vKey

    Set NarrowKeysByCodeSpace = cOut

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsSourcesSearch.NarrowKeysByCodeSpace", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : The values of an attribute still reachable under a filter, sorted - what a
'                   reactive selector is rebuilt from after every change
'-- Prerequisites : none - builds the index if it is not there
'-- Invoked       : ufMapsInfos>PopulateCodeSpaceTree,
'                   >PopulateLibraryTree, >PopulateProjectionTree, >PopulateSourceTree
'-- Args          : eAttribute  - the attribute
'                   dctFilter   - the current filter ; Nothing = the whole catalogue
'-- Returns       : a Collection of String, empty values dropped
'-- N.B           : eAttribute is dropped from the filter before matching : choosing a value in a tree
'                   would otherwise reduce that same tree to the value chosen
'-- N.B           : a selector is populated from what exists, never from a fixed enumeration, which would
'                   offer values that no source carries
'-- N.B           : the sort is lexicographic, "1000" before "25" : harmless on the code attributes, wrong
'                   on Sectors, which feeds thresholds and never a raw value list
'----------------------------------------------------------
Public Function ReachableValues( _
    ByVal eAttribute As peFCT_MSINDX_ATTRIBTS, _
    Optional ByRef dctFilter As gpcDictionary) As Collection

    On Error GoTo ErrH:

Dim oList   As gpcSortableList
Dim dctSeen As gpcDictionary
Dim cKeys   As Collection
Dim asOut()
Dim vKey    As Variant
Dim sValue  As String
Dim i       As Long

    Set ReachableValues = New Collection

    Set cKeys = Me.SourceKeysMatchingFilter(dctFilter, eAttribute)
    If cKeys.Count = 0 Then Exit Function

    Set oList = SourcesIndex.GetList(GetAttributeListKey(eAttribute))
    Set dctSeen = New gpcDictionary

    For Each vKey In cKeys
        sValue = Trim$(CStr(oList.Item(CStr(vKey)) & vbNullString))
        If Len(sValue) > 0 Then
            If Not dctSeen.Exists(sValue) Then dctSeen(sValue) = vbNullString
        End If
    Next

    If dctSeen.Count = 0 Then Exit Function

    ReDim asOut(1 To dctSeen.Count)
    i = 0
    For Each vKey In dctSeen.Keys
        i = i + 1
        asOut(i) = CStr(vKey)
    Next
    fmodArraysFunctions.Sort asOut, LBound(asOut), UBound(asOut)

    For i = LBound(asOut) To UBound(asOut)
        ReachableValues.Add asOut(i)
    Next i

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsSourcesSearch.ReachableValues", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : The code spaces still reachable under a filter - every level of every source -, each
'                   with the taxonomy nodes of the sources that carry it : what the code-space selector
'                   needs to place a space under a territory only where a source covers it
'-- Prerequisites : none - builds the index if it is not there
'-- Invoked       : ufMapsInfos>PopulateCodeSpaceTree
'-- Args          : dctFilter - the current filter ; Nothing = the whole catalogue
'-- Returns       : a gpcDictionary, its keys sorted : code space -> gpcDictionary of taxonomy node IDs,
'                   a set ("" for an untagged source)
'-- N.B           : same facet rule as ReachableValues : the code-space attribute is dropped from the filter
'----------------------------------------------------------
Public Function ReachableCodeSpaceNodes(Optional ByRef dctFilter As gpcDictionary) As gpcDictionary

    On Error GoTo ErrH:

Dim oSpaces     As gpcSortableList
Dim oNodes      As gpcSortableList
Dim dctFound    As gpcDictionary
Dim dctNodes    As gpcDictionary
Dim asOut()                         'Variant, as fmodArraysFunctions>Sort takes it
Dim vKey        As Variant, vSpace As Variant
Dim sSpace      As String, sNode As String
Dim i           As Long

    Set ReachableCodeSpaceNodes = New gpcDictionary

    Set oSpaces = SourcesIndex.GetList(csATTRIB_CODESPACES)
    Set oNodes = SourcesIndex.GetList(csATTRIB_TAXONOMY)
    Set dctFound = New gpcDictionary

    For Each vKey In Me.SourceKeysMatchingFilter(dctFilter, peFCT_MSINDX_ATTRIBT_CODESPACES)
        sNode = Trim$(CStr(oNodes.Item(CStr(vKey)) & vbNullString))
        For Each vSpace In Split(CStr(oSpaces.Item(CStr(vKey)) & vbNullString), ThisWorkbook.PROJECTFIELDSPLITTER)
            sSpace = Trim$(CStr(vSpace))
            If Len(sSpace) > 0 Then
                If Not dctFound.Exists(sSpace) Then dctFound.Add sSpace, New gpcDictionary
                Set dctNodes = dctFound.Item(sSpace)
                dctNodes(sNode) = vbNullString
            End If
        Next vSpace
    Next vKey

    If dctFound.Count = 0 Then Exit Function

'---- sorted, as ReachableValues is : the selector lists its unclassified spaces in this order
    ReDim asOut(1 To dctFound.Count)
    i = 0
    For Each vSpace In dctFound.Keys
        i = i + 1
        asOut(i) = CStr(vSpace)
    Next vSpace
    fmodArraysFunctions.Sort asOut, LBound(asOut), UBound(asOut)

    For i = LBound(asOut) To UBound(asOut)
        ReachableCodeSpaceNodes.Add asOut(i), dctFound.Item(asOut(i))
    Next i

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsSourcesSearch.ReachableCodeSpaceNodes", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : The filter value of a code-space tick : the space, scoped to a territory when one is given
'-- Prerequisites : none
'-- Invoked       : ufMapsInfos>AddCodeSpaceTypeNode, >CodeSpaceTickOfNode
'-- Args          : sCodeSpace - the space, as the index holds it
'                   sTerritory - a taxonomy node ID ; "" = the space anywhere
'-- Returns       : "<space>" or "<space>@<territory>"
'-- N.B           : the format is owned here, where NarrowKeysByCodeSpace reads it back : a caller builds a
'                   tick through this function, never by hand. A plain space stays a valid tick - the
'                   groups-list wizard (mxMapsGroupsListSheet) filters on bare spaces
'----------------------------------------------------------
Public Function CodeSpaceTick(ByVal sCodeSpace As String, ByVal sTerritory As String) As String

    If Len(sTerritory) = 0 Then
        CodeSpaceTick = sCodeSpace
    Else
        CodeSpaceTick = sCodeSpace & csCODESPACE_TICK_SEPARATOR & sTerritory
    End If

End Function

'----------------------------------------------------------
'-- Purpose       : One value of the index for one source
'-- Prerequisites : none - builds the index if it is not there
'-- Invoked       : mxMaps>GetAvailableMapSources, >GetAvailableMapSourcesTaxonomyIDs ;
'                   mxMapsTaxonomyCoverage>BuildSourcesGroups, >DisplayNodesCovering
'-- Args          : sSourceKey - the composite source key ; eAttribute - the attribute
'-- Returns       : the value ; "" when that source has no row - Tolerant by contract
'----------------------------------------------------------
Public Function ValueOf(ByVal sSourceKey As String, ByVal eAttribute As peFCT_MSINDX_ATTRIBTS) As String

    On Error GoTo ErrH:

Dim oList As gpcSortableList

    If Len(sSourceKey) = 0 Then Exit Function

'---- RowsHeaders belongs to the table - the row keys are shared by every list, which is
'     also why the test is semantically right here : it asks whether this source has a row
'     at all, not whether one list happens to hold it
    If Not SourcesIndex.RowsHeaders.Exists(sSourceKey) Then Exit Function
    
    Set oList = SourcesIndex.GetList(GetAttributeListKey(eAttribute))
    ValueOf = CStr(oList.Item(sSourceKey) & vbNullString)

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsSourcesSearch.ValueOf", Err.Description, Erl

End Function

