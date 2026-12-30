VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "mxMapsTaxonomyCoverage"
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
' Class name    : mxMapsTaxonomyCoverage
' Hierarchy     : ThisWorkbook > mxMaps > mxMapsTaxonomyCoverage
' Purpose       : Tells which map sources can serve a taxonomy node, directly or through one of
'                 their groups : one row per (source, groups list, group) holding at least one
'                 sector, filed under the group's taxonomy node
'                 Built lazily on first use, cached for the session, dropped by Invalidate
' Depends on    : mxMapsSourcesSearch, mxMapsGroupsListSheet, mxMapsLibraries, mxMapsLocalizer,
'                 mxMapSourceSheet, gpcTable, gpcSortableList, gpcDictionary
'
'------------------------------------------------------------------------------


'--------------------------------------
' Enumerations
'--------------------------------------
' Public  Enum peFCT_MSINDX_GSRCATTS                                                        : the attributes of a sources group - one table list each
'--------------------------------------

'--------------------------------------
' Properties
'--------------------------------------
' SourcesGroupsTable                        gpcTable                            Read-Only   : the sources groups table, built on first read
'--------------------------------------

'--------------------------------------
' Methods
'--------------------------------------
' Private BuildSourcesGroups                ()                                              : (re)builds the table, one call per compatible (source, list)
' Public  SourcesGroupsOfNode               (Optional ByVal sNodeID As String) _
'                                                                             As Collection : the sources group keys sitting on one taxonomy node
' Public  SourcesGroupValue                 (ByVal sSourcesGroupKey As String, _
'                                            ByVal eAttribute As peFCT_MSINDX_GSRCATTS) _
'                                                                                 As String : one value of the table - tolerant, like ValueOf
' Public  DisplayNodesCovering              (ByVal colNodes As Collection) As Collection    : the display nodes covering a set of taxonomy nodes
' Private PairIsCompatible                  (ByVal sListCode As String, _
'                                            ByVal sCodeSpace As String, _
'                                            ByVal lWidth As Long) As Boolean               : whether a groups list can serve a map source at all
' Private GroupDefOf                        (ByRef avGroups As Variant, _
'                                            ByVal sGroupID As String) As Variant           : the native short label and the taxonomy node of a group
' Private GetText                           (ByVal sStringID As String) As String           : wrapper over MapsLocalizer.GetText
'--------------------------------------

Option Explicit

'---- Class variables
Private coSourcesGroups             As gpcTable
Private clBuiltOnGeneration         As Long     ' MapsSourcesSearch.Generation this table was built on

'---- Class constants
'-- SourcesGroups list IDs
Private Const csGRPSRC_SOURCEKEY    As String = "GrpSrcSourceKey"
Private Const csGRPSRC_LISTCODE     As String = "GrpSrcListCode"
Private Const csGRPSRC_GROUPID      As String = "GrpSrcGroupID"
Private Const csGRPSRC_NODE         As String = "GrpSrcNode"
Private Const csGRPSRC_SECTORS      As String = "GrpSrcSectors"
Private Const csGRPSRC_LABEL        As String = "GrpSrcLabel"
Private Const csGRPSRC_LIBRARY      As String = "GrpSrcLibrary"


'----------------------------------------------------------
' Public enumerations
'----------------------------------------------------------

'-- Attributes of the sources groups table - a different row space from the sources index :
'   one row per (source, list, group) that actually holds sectors
Public Enum peFCT_MSINDX_GSRCATTS
    peFCT_MSINDX_GSRCATT_SOURCEKEY = 1 '1-based so that 0 is never a valid attribute
    peFCT_MSINDX_GSRCATT_LISTCODE
    peFCT_MSINDX_GSRCATT_GROUPID
    peFCT_MSINDX_GSRCATT_NODE
    peFCT_MSINDX_GSRCATT_SECTORS
    peFCT_MSINDX_GSRCATT_LABEL
    peFCT_MSINDX_GSRCATT_LIBRARY
End Enum


'----------------------------------------------------------
' Properties
'----------------------------------------------------------

'----------------------------------------------------------
'-- Purpose       : The sources groups table, built on first read
'-- Prerequisites : none
'-- Invoked       : Me>SourcesGroupsOfNode, >SourcesGroupValue
'-- Returns       : the gpcTable, one row per non-empty sources group
'----------------------------------------------------------
Private Property Get SourcesGroupsTable() As gpcTable

    On Error GoTo ErrH:

'---- rebuilt when missing, and when the sources index was invalidated since : this table is
'     derived from it, so its freshness is read there rather than remembered by the callers
    If coSourcesGroups Is Nothing _
      Or clBuiltOnGeneration <> ThisWorkbook.Maps.MapsSourcesSearch.Generation Then BuildSourcesGroups
    Set SourcesGroupsTable = coSourcesGroups

    Exit Property

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsTaxonomyCoverage.SourcesGroupsTable", Err.Description, Erl

End Property


'----------------------------------------------------------
' Methods
'----------------------------------------------------------

'----------------------------------------------------------
'-- Purpose       : (Re)builds the sources groups table : every (source, groups list, group) that holds
'                   at least one sector of that source
'-- Prerequisites : none - the sources table builds itself first
'-- Invoked       : Me>SourcesGroupsTable
'-- Args          : None
'-- N.B           : one call per pair, never per group : GetNewMapGroupSectorCounts answers every
'                   group at once. Its twin GetNewMapGroupsBySourceID would cost one call per group
'                   in TAGS mode - 132 calls instead of 18 on the same catalogue
'----------------------------------------------------------
Private Sub BuildSourcesGroups()

    On Error GoTo ErrH:

Dim oSheet          As Worksheet
Dim mxSrc           As mxMapSourceSheet
Dim dctCounts       As gpcDictionary
Dim dctDefs         As gpcDictionary
Dim avGroupsLists() As Variant
Dim avGroups()      As Variant
Dim avDef           As Variant
Dim vGroup          As Variant
Dim sSourceKey      As String, sListCode As String, sGroupID As String
Dim sCodeSpace      As String, sHolder As String, sSrcLabel As String
Dim sGrpTransCode   As String, sLang As String, sSep As String
Dim oGrpTransWbk    As Workbook
Dim sUID            As String, sFolder As String, sFile As String, sCode As String
Dim lPaddedIDLength As Long
Dim vKey            As Variant
Dim cSrcMtchgKeys   As Collection
Dim i               As Long

    With ThisWorkbook.Maps

    clBuiltOnGeneration = .MapsSourcesSearch.Generation
    Set cSrcMtchgKeys = .MapsSourcesSearch.SourceKeysMatchingFilter   'forces the sources table, and reuses it
    
    avGroupsLists = .MapsGroupsListSheet.GetAvailableGroupsLists
    sLang = .MapsLocalizer.Language
    sSep = GetText("UFM_UFMINFOS_CTL_VLUE_COUPLESEPARATOR")

    Set coSourcesGroups = New gpcTable
    With coSourcesGroups
        .AddNewList csGRPSRC_SOURCEKEY
        .AddNewList csGRPSRC_LISTCODE
        .AddNewList csGRPSRC_GROUPID
        .AddNewList csGRPSRC_NODE
        .AddNewList csGRPSRC_SECTORS
        .AddNewList csGRPSRC_LABEL
        .AddNewList csGRPSRC_LIBRARY
    End With

'---- The group definitions of each groups list, read once : they do not vary from one source to the next
    Set dctDefs = New gpcDictionary
    For i = LBound(avGroupsLists, 1) To UBound(avGroupsLists, 1)
        sListCode = Trim$(CStr(avGroupsLists(i, 1)))
        If Len(sListCode) > 0 Then _
            dctDefs(sListCode) = .MapsGroupsListSheet.GetGroupsList(sListCode)
    Next i

    For Each vKey In cSrcMtchgKeys

    '-- Sets oSheet and map source sheet by identification key
        sSourceKey = CStr(vKey)
        .MapsLibraries.GetMapSourceKeyComponents sSourceKey, sUID, sFolder, sFile, sCode
        Set oSheet = .MapsLibraries.SheetByFullKey(sUID, sFolder, sFile, sCode)
        Set mxSrc = New mxMapSourceSheet
        mxSrc.SetSourceSheetIdentity oSheet
        
    '-- Gets code space, source label and holder library
        sCodeSpace = mxSrc.GetSettingsCodeSpaceOfLevel(1)
        sSrcLabel = .MapsSourcesSearch.ValueOf(sSourceKey, peFCT_MSINDX_ATTRIBT_LABEL)
        sHolder = .MapsSourcesSearch.ValueOf(sSourceKey, peFCT_MSINDX_ATTRIBT_LIBRARY)

    '-- Gets padded IDs length to serve PairIsCompatible
    '   The padded IDs length is read, not re-derived from data, for performance reasons.
        lPaddedIDLength = mxSrc.GetSettingsPaddedIDLength
        If lPaddedIDLength = 0 Then _
            Err.Raise peERR_ERRHDL_CODENBR_SETTINGNOTSTAMPED, "mxMapsTaxonomyCoverage.BuildSourcesGroups", _
                "Source '" & sSourceKey & "' carries no ID pad width : re-finalize it."
        
        For i = LBound(avGroupsLists, 1) To UBound(avGroupsLists, 1)
            sListCode = Trim$(CStr(avGroupsLists(i, 1)))
            If Len(sListCode) > 0 Then
                
                If PairIsCompatible(sListCode, sCodeSpace, lPaddedIDLength) Then

                    Set dctCounts = mxSrc.GetNewMapGroupSectorCounts(sListCode)
                    avGroups = dctDefs(sListCode)
                    sGrpTransCode = ThisWorkbook.Maps.MapsGroupsListSheet.GroupsListTranslationSheetCodeName(sListCode)
                    Set oGrpTransWbk = ThisWorkbook.Maps.MapsGroupsListSheet.GroupsListTranslationWorkbook(sListCode)

                    For Each vGroup In dctCounts.Keys
                        sGroupID = CStr(vGroup)
                        avDef = GroupDefOf(avGroups, sGroupID)
                        If Not IsEmpty(avDef) Then
                            With coSourcesGroups
                                sSourceKey = ThisWorkbook.Maps.MapsLibraries.MakeMapSourceGroupKey(oSheet, sListCode, sGroupID)
                                .AddToList csGRPSRC_SOURCEKEY, sSourceKey, CStr(vKey)
                                .AddToList csGRPSRC_LISTCODE, sSourceKey, sListCode
                                .AddToList csGRPSRC_GROUPID, sSourceKey, sGroupID
                                .AddToList csGRPSRC_NODE, sSourceKey, CStr(avDef(1))
                                .AddToList csGRPSRC_SECTORS, sSourceKey, CStr(dctCounts(vGroup))
                                .AddToList csGRPSRC_LIBRARY, sSourceKey, sHolder
                                .AddToList csGRPSRC_LABEL, sSourceKey, sSrcLabel & sSep & _
                                    ThisWorkbook.Maps.MapsLocalizer.GetLocalizedMapItemText( _
                                        oGrpTransWbk, sGrpTransCode, sLang, sGroupID, _
                                        peOBJ_MAPSRC_TXTTYPE_SHORTGROUPLABEL, CStr(avDef(0)))
                            End With
                        End If
                    Next vGroup

                End If
            
            End If
        Next i

        Set mxSrc = Nothing

    Next vKey

    End With

    Exit Sub

ErrH:
    Dim lErrN As Long, sErrSrc As String, sErrDesc As String, lErrLine As Long
    lErrN = Err.Number: sErrSrc = Err.Source: sErrDesc = Err.Description: lErrLine = Erl
    On Error Resume Next
    Set coSourcesGroups = Nothing
    Set mxSrc = Nothing
    On Error GoTo 0
    fmodErrors_RaiseError lErrN, sErrSrc, "mxMapsTaxonomyCoverage.BuildSourcesGroups", sErrDesc, lErrLine

End Sub

'----------------------------------------------------------
'-- Purpose       : The sources group keys sitting on one taxonomy node
'-- Prerequisites : none - builds the sources groups table if it is not there
'-- Invoked       : Me>DisplayNodesCovering ; mxMaps>GetAvailableMapSourceGroups,
'                   >GetAvailableMapSourcesTaxonomyIDs
'-- Args          : sNodeID - the node ; "" returns every sources group that carries a node
'-- Returns       : a Collection of sources group keys
'-- N.B           : a group with no taxonomy node is never offered under one : the A2 field is optional
'----------------------------------------------------------
Public Function SourcesGroupsOfNode(Optional ByVal sNodeID As String = vbNullString) As Collection

    On Error GoTo ErrH:

Dim oList   As gpcSortableList
Dim vKey    As Variant
Dim sNode   As String

    Set SourcesGroupsOfNode = New Collection
    Set oList = SourcesGroupsTable.GetList(csGRPSRC_NODE)

    For Each vKey In SourcesGroupsTable.RowsHeaders.Keys
        sNode = Trim$(CStr(oList.Item(CStr(vKey)) & vbNullString))
        If Len(sNode) > 0 Then
            If Len(sNodeID) = 0 Or sNode = sNodeID Then SourcesGroupsOfNode.Add CStr(vKey)
        End If
    Next

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsTaxonomyCoverage.SourcesGroupsOfNode", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : One value of the sources groups table
'-- Prerequisites : none
'-- Invoked       : Me>DisplayNodesCovering ; mxMaps>GetAvailableMapSourceGroups,
'                   >GetAvailableMapSourcesTaxonomyIDs
'-- Args          : sSourcesGroupKey - the 6-leg key ; eAttribute - the attribute
'-- Returns       : the value ; "" when that sources group has no row - tolerant, like ValueOf
'----------------------------------------------------------
Public Function SourcesGroupValue( _
    ByVal sSourcesGroupKey As String, _
    ByVal eAttribute As peFCT_MSINDX_GSRCATTS) As String

    On Error GoTo ErrH:

Dim oList As gpcSortableList
Dim sID   As String

    If Len(sSourcesGroupKey) = 0 Then Exit Function
    If Not SourcesGroupsTable.RowsHeaders.Exists(sSourcesGroupKey) Then Exit Function

    Select Case eAttribute
        Case peFCT_MSINDX_GSRCATT_SOURCEKEY: sID = csGRPSRC_SOURCEKEY
        Case peFCT_MSINDX_GSRCATT_LISTCODE:  sID = csGRPSRC_LISTCODE
        Case peFCT_MSINDX_GSRCATT_GROUPID:   sID = csGRPSRC_GROUPID
        Case peFCT_MSINDX_GSRCATT_NODE:      sID = csGRPSRC_NODE
        Case peFCT_MSINDX_GSRCATT_SECTORS:   sID = csGRPSRC_SECTORS
        Case peFCT_MSINDX_GSRCATT_LABEL:     sID = csGRPSRC_LABEL
        Case peFCT_MSINDX_GSRCATT_LIBRARY:   sID = csGRPSRC_LIBRARY
        Case Else: Exit Function
    End Select

    Set oList = SourcesGroupsTable.GetList(sID)
    SourcesGroupValue = CStr(oList.Item(sSourcesGroupKey) & vbNullString)

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsTaxonomyCoverage.SourcesGroupValue", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : The display nodes covering a set of taxonomy nodes : the nodes themselves, plus
'                   the display node of every source holding a sources group on one of them
'-- Prerequisites : none - builds the sources groups table if it is not there
'-- Invoked       : ufMapsInfos>SelectorScopeFilter
'-- Args          : colNodes - the taxonomy node IDs
'-- Returns       : a Collection of node IDs, without duplicates ; empty when colNodes is Nothing
'-- N.B           : a terminal node such as Africa carries no source of its own - the world map sits
'                   on the root - but it carries sources groups of that map : the root covers
'                   Africa, and comes back with it
'----------------------------------------------------------
Public Function DisplayNodesCovering(ByVal colNodes As Collection) As Collection

    On Error GoTo ErrH:

Dim dctNodes    As gpcDictionary
Dim vNode       As Variant
Dim vKey        As Variant
Dim sNode       As String

    Set DisplayNodesCovering = New Collection
    If colNodes Is Nothing Then Exit Function

'---- the nodes themselves : a node always covers itself
    Set dctNodes = New gpcDictionary
    For Each vNode In colNodes
        dctNodes(CStr(vNode)) = vbNullString
    Next

'---- every source holding a sources group on one of those nodes brings its own display node in
    For Each vNode In colNodes
        For Each vKey In Me.SourcesGroupsOfNode(CStr(vNode))
            sNode = ThisWorkbook.Maps.MapsSourcesSearch.ValueOf( _
                        Me.SourcesGroupValue(CStr(vKey), peFCT_MSINDX_GSRCATT_SOURCEKEY), _
                        peFCT_MSINDX_ATTRIBT_DISPLAYNODE)
            If Len(sNode) > 0 Then
                If Not dctNodes.Exists(sNode) Then dctNodes(sNode) = vbNullString
            End If
        Next
    Next

    For Each vNode In dctNodes.Keys
        DisplayNodesCovering.Add CStr(vNode)
    Next

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsTaxonomyCoverage.DisplayNodesCovering", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Whether a groups list can serve a map source at all
'-- Prerequisites : none
'-- Invoked       : Me>BuildSourcesGroups
'-- Args          : sListCode  - the list ;
'                   sCodeSpace - the source's level-1 code space ;
'                   lWidth     - the source's group prefix width (PaddedIDLength)
'-- Returns       : True when the pair is worth an intersection
'-- N.B           : the twin of ufMapChoice>FillGroupsListsCombo, deliberately duplicated rather
'                   than shared : the wizard filters a combo from a mounted source, this filters an
'                   index from a key. Both must say the same thing, so any change here goes there
'                   - a pair the wizard would refuse must never surface as a sources group.
'                   An undeclared side - source or list - is incompatible.
'----------------------------------------------------------
Private Function PairIsCompatible( _
    ByVal sListCode As String, _
    ByVal sCodeSpace As String, _
    ByVal lWidth As Long) As Boolean

    On Error GoTo ErrH:

    With ThisWorkbook.Maps.MapsGroupsListSheet
        '-- an undeclared side matches nothing : GroupsListKeyColumnHeader answers empty both when the
        '   source declares no space and when the list declares none
        PairIsCompatible = (Len(.GroupsListKeyColumnHeader(sListCode, sCodeSpace)) > 0)
        If PairIsCompatible And lWidth > 0 Then _
            PairIsCompatible = (.GroupsListMaxGroupIDLength(sListCode) <= lWidth)
    End With

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsTaxonomyCoverage.PairIsCompatible", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : The native short label and the taxonomy node of one group
'-- Prerequisites : avGroups from GetGroupsList
'-- Invoked       : Me>BuildSourcesGroups
'-- Args          : avGroups - the group block ; sGroupID - the raw GroupID
'-- Returns       : Array(short label, taxonomy node) ; empty when the group is unknown
'----------------------------------------------------------
Private Function GroupDefOf(ByRef avGroups As Variant, ByVal sGroupID As String) As Variant

    On Error GoTo ErrH:

Dim i As Long

    For i = LBound(avGroups, 1) To UBound(avGroups, 1)
        If Trim$(CStr(avGroups(i, peFCT_GLISTS_COLINDX_SOURCEID))) = sGroupID Then
            GroupDefOf = Array(CStr(avGroups(i, peFCT_GLISTS_COLINDX_SHORTLABEL)), _
                               Trim$(CStr(avGroups(i, peFCT_GLISTS_COLINDX_TAXONOMYID) & vbNullString)))
            Exit Function
        End If
    Next i

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsTaxonomyCoverage.GroupDefOf", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Wrapper for ThisWorkbook.Maps.MapsLocalizer.GetText function
'-- Prerequisites : None
'-- Invoked       : Me>BuildSourcesGroups
'-- Args          : text ID
'-- Returns       : localized text
'----------------------------------------------------------
Private Function GetText(ByVal sStringID As String) As String

    GetText = ThisWorkbook.Maps.MapsLocalizer.GetText(sStringID)

End Function

