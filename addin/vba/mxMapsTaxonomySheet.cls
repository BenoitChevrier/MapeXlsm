VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "mxMapsTaxonomySheet"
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
' Class name    : mxMapsTaxonomySheet
' Hierarchy     : ThisWorkbook > mxMaps > mxMapsTaxonomySheet
' Purpose       : Owns the add-in maps taxonomy (UN M49 geoscheme) : node identity, hierarchy walking and localized node labels.
'                 Node IDs are materialized paths ("1|150|155|276"), so a node ID carries its own ancestry.
'                 The two sheets it reads - Maps_Taxonomy and its translation matrix - live in the reference library
' Depends on    : mxMaps, mxMapsSheets, mxMapsLocalizer, gpcDictionary, fmodRangesFunctions
'
'------------------------------------------------------------------------------


'--------------------------------------
' Enumerations
'--------------------------------------
' Private Enum ceRNG_MPSTXO_COL                                                         : maps taxonomy sheet columns
' Private Enum ceRNG_MPSTXO_ROW                                                         : maps taxonomy sheet rows
'--------------------------------------

'--------------------------------------
' Properties
'--------------------------------------
' TaxonomySheet                         Worksheet                           Read-Only   : the Maps_Taxonomy sheet in the reference library (fails loud if missing)
' RootNodeID                            String                              Read-Only   : ID of the synthetic root node
' TreeMaxDepth                          Integer                             Read-Only   : deepest level the taxonomy tree displays
'--------------------------------------

'--------------------------------------
' Methods
'--------------------------------------
' Public  NodeExists                    (ByVal sNodeID As String) As Boolean            : True if the node is in the taxonomy
' Public  GetNodeLabel                  (ByVal sNodeID As String, _
'                                        Optional ByVal sLang As String) As String      : localized label, falls back to the native one
' Public  GetParentNodeID               (ByVal sNodeID As String) As String             : parent node ID ; empty for a root
' Public  GetNodeDepth                  (ByVal sNodeID As String) As Integer            : 1 = class, 4 = country
' Public  GetNodeAncestors              (ByVal sNodeID As String) As Collection         : ancestor IDs, root first, node excluded
' Public  AreOnSameLineage              (ByVal sNodeA As String, _
'                                        ByVal sNodeB As String) As Boolean             : same node, or one an ancestor of the other
' Public  ClearCache                    ()                                              : drops the nodes cache
' Public  GetSourceNodeID               (ByVal sSourceTaxonomyID As String) As String   : the taxonomy node of a source (other maps when untagged or unknown)
' Public  GetNodeCounts                 (ByRef dctOwn As gpcDictionary, _
'                                        ByRef dctCumulative As gpcDictionary, _
'                                        Optional ByVal bOnlyAvailableMaps As Boolean = True, _
'                                        Optional ByRef dctFilter As gpcDictionary, _
'                                        Optional ByVal bWithSourcesGroups As Boolean = True) : own and cumulative map counts of every node
' Private IncrementNodeCount            (ByRef dctCounts As gpcDictionary, _
'                                        ByVal sNodeID As String)                       : adds one to a node's count
' Public  GetDisplayNodeID              (ByVal sNodeID As String) As String             : the display node of a taxonomy ID (truncated to the display depth)
' Public  GetNodeIDs                    () As Collection                                : every taxonomy node ID, root excluded
' Public  FillTaxonomyTree              (ByRef oTree As gpcTreeView, _
'                                        ByVal iMaxDepth As Integer)                    : fills an empty tree view : root expanded, nodes collapsed
' Private LoadTaxonomyNodes             ()                                              : builds the nodes cache from the sheet
'--------------------------------------

Option Explicit

'----- Class instance
Private cdctNodes                       As gpcDictionary    'node ID -> native label
Private coTaxonomyWorkbook              As Workbook         'the workbook holding the taxonomy and its matrix, set with the nodes cache

'----- Class constants
Private Const csCODENAME_TAXONOMY       As String = "MapsTaxonomy"
Private Const _
    csCODENAME_TAXONOMYTRANSLATION      As String = "MapsTaxonomyTranslation"

Private Const csNODE_ROOT               As String = "MAPS"  'synthetic tree root over the classes

Private Const csNODE_OTHERMAPS          As String = "0"     'catch-all class for untagged sources
Private Const ciTREE_MAXDEPTH           As Integer = 3      'the tree stops at sub-region ; deeper nodes only push their counts upward

'----- Class enumerations
'-- Columns of the Maps_Taxonomy sheet. Explicit numbering : four (ID, label, code)
'   blocks, one per level, laid side by side.
Private Enum ceRNG_MPSTXO_COL
    ceRNG_MPSTXO_COL_CLASS_ID = 1             'col A : class node ID
    ceRNG_MPSTXO_COL_CLASS_LABEL = 2          'col B : class native label
    ceRNG_MPSTXO_COL_CLASS_CODE = 3           'col C : class M49 code
    ceRNG_MPSTXO_COL_SUB1_ID = 4              'col D : subdivision 1 node ID
    ceRNG_MPSTXO_COL_SUB1_LABEL = 5           'col E
    ceRNG_MPSTXO_COL_SUB1_CODE = 6            'col F
    ceRNG_MPSTXO_COL_SUB2_ID = 7              'col G : subdivision 2 node ID
    ceRNG_MPSTXO_COL_SUB2_LABEL = 8           'col H
    ceRNG_MPSTXO_COL_SUB2_CODE = 9            'col I
    ceRNG_MPSTXO_COL_SUB3_ID = 10             'col J : subdivision 3 node ID
    ceRNG_MPSTXO_COL_SUB3_LABEL = 11          'col K
    ceRNG_MPSTXO_COL_SUB3_CODE = 12           'col L
    ceRNG_MPSTXO_COL_SUB3_ISOCODE = 13        'col M : ISO 3166-1 alpha-3
End Enum

Private Enum ceRNG_MPSTXO_ROW
    ceRNG_MPSTXO_ROW_HEADER = 1
    ceRNG_MPSTXO_ROW_FIRSTDATA = 2
End Enum


'----------------------------------------------------------
' Properties
'----------------------------------------------------------

''''''''''''''
' TaxonomySheet
''''''''''''''
Public Property Get TaxonomySheet() As Worksheet
    On Error GoTo ErrH:
    Set TaxonomySheet = _
        ThisWorkbook.Maps.MapsLibraries.RequiredSheetByCodeName(csCODENAME_TAXONOMY, peOBJ_MXTPES_LIBROLE_REFERENCE)
    Exit Property
ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsTaxonomySheet.TaxonomySheet", Err.Description, Erl
End Property

''''''''''''''
' RootNodeID
''''''''''''''
Public Property Get RootNodeID() As String
    RootNodeID = csNODE_ROOT
End Property

''''''''''''''
' TreeMaxDepth
''''''''''''''
Public Property Get TreeMaxDepth() As Integer
    TreeMaxDepth = ciTREE_MAXDEPTH
End Property



'----------------------------------------------------------
' Methods
'----------------------------------------------------------

'----------------------------------------------------------
'-- Purpose       : Builds the nodes cache : one entry per distinct node ID found in
'                   the four level blocks, holding its native (English) label.
'                   249 sheet rows collapse into ~279 nodes.
'-- Prerequisites : the Maps_Taxonomy sheet exists
'-- Invoked       : Me>GetNodeCounts, >GetNodeIDs, >GetNodeLabel, >NodeExists
'----------------------------------------------------------
Private Sub LoadTaxonomyNodes()

    On Error GoTo ErrH:

Dim avTaxo()    As Variant
Dim avPairs     As Variant
Dim i           As Long, j As Long
Dim sNodeID     As String, sLabel As String

    Set cdctNodes = New gpcDictionary
    '-- read once with the nodes : GetNodeLabel runs per tree node, and resolving the sheet each time
    '   would walk every library
    Set coTaxonomyWorkbook = Me.TaxonomySheet.Parent

'---- N.B: the range starts at column A, so the array column indexes coincide with the ceRNG_MPSTXO_COL values.
    avTaxo = fmodRangesFunctions.GetBlockAsArray( _
                Me.TaxonomySheet, _
                ceRNG_MPSTXO_ROW_FIRSTDATA, ceRNG_MPSTXO_COL_CLASS_ID, _
                0, ceRNG_MPSTXO_COL_SUB3_ISOCODE)

'---- The four (ID column, label column) pairs, from class down to country
    avPairs = Array( _
        Array(ceRNG_MPSTXO_COL_CLASS_ID, ceRNG_MPSTXO_COL_CLASS_LABEL), _
        Array(ceRNG_MPSTXO_COL_SUB1_ID, ceRNG_MPSTXO_COL_SUB1_LABEL), _
        Array(ceRNG_MPSTXO_COL_SUB2_ID, ceRNG_MPSTXO_COL_SUB2_LABEL), _
        Array(ceRNG_MPSTXO_COL_SUB3_ID, ceRNG_MPSTXO_COL_SUB3_LABEL))

    For i = LBound(avTaxo, 1) To UBound(avTaxo, 1)
        For j = LBound(avPairs) To UBound(avPairs)
            sNodeID = Trim$(CStr(avTaxo(i, avPairs(j)(0))))
            sLabel = Trim$(CStr(avTaxo(i, avPairs(j)(1))))
            If Len(sNodeID) > 0 And Len(sLabel) > 0 Then
                If Not cdctNodes.Exists(sNodeID) Then cdctNodes.Add sNodeID, sLabel
            End If
        Next j
    Next i

'---- Synthetic root : localizable like any node (translation key "MAPS")
    If Not cdctNodes.Exists(csNODE_ROOT) Then cdctNodes.Add csNODE_ROOT, "Maps"

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsTaxonomySheet.LoadTaxonomyNodes", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : True if the node ID belongs to the taxonomy.
'-- Invoked       : Me>GetSourceNodeID ; mxMapsCodeSpacesSheet>LoadReferenceSheets ;
'                   mxMapsGroupsListSheet>CheckGroupsRows, >ControlGroupsMatrix
'-- Args          : sNodeID - the node ID to test
'----------------------------------------------------------
Public Function NodeExists(ByVal sNodeID As String) As Boolean
    On Error GoTo ErrH:
    If cdctNodes Is Nothing Then LoadTaxonomyNodes
    NodeExists = cdctNodes.Exists(sNodeID)
    Exit Function
ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsTaxonomySheet.NodeExists", Err.Description, Erl
End Function

'----------------------------------------------------------
'-- Purpose       : The node's label in the target language, falling back to the
'                   native label held on the taxonomy sheet.
'-- Prerequisites : none (tolerant : an unknown node yields an empty string)
'-- Invoked       : Me>FillTaxonomyTree ; mxMapsGroupsListSheet>ControlGroupsMatrix, >TaxonomyNodeHeader ;
'                   ufTaxonomyNodePicker>ShowNode ; ufMapsInfos>AddCodeSpaceTerritoryNode, >TaxonomyNodeCaption ;
'                   xdevProjectObjectsTests>xdevProbeCodeSpaces
'-- Args          : sNodeID - the node ID
'                   sLang   - target language ; defaults to the UI language
'-- Returns       : the localized label
'----------------------------------------------------------
Public Function GetNodeLabel(ByVal sNodeID As String, Optional ByVal sLang As String) As String

    On Error GoTo ErrH:

    If cdctNodes Is Nothing Then LoadTaxonomyNodes
    If Not cdctNodes.Exists(sNodeID) Then Exit Function

    If Len(sLang) = 0 Then sLang = ThisWorkbook.Maps.MapsLocalizer.Language

    GetNodeLabel = ThisWorkbook.Maps.MapsLocalizer.GetLocalizedMapItemText( _
        coTaxonomyWorkbook, csCODENAME_TAXONOMYTRANSLATION, sLang, sNodeID, _
        peOBJ_MAPSRC_TXTTYPE_TAXONOMYLABEL, cdctNodes(sNodeID))

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsTaxonomySheet.GetNodeLabel", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : The parent node ID, i.e. the materialized path minus its last
'                   segment. Empty for a root node.
'-- Invoked       : Me>FillTaxonomyTree ; ufMapsInfos>PopulateCodeSpaceTree, >PopulateTaxonomyTree
'-- Args          : sNodeID - the node ID
'----------------------------------------------------------
Public Function GetParentNodeID(ByVal sNodeID As String) As String

    On Error GoTo ErrH:

Dim lPos As Long

    lPos = InStrRev(sNodeID, ThisWorkbook.PROJECTFIELDSPLITTER)
    If lPos > 0 Then GetParentNodeID = Left$(sNodeID, lPos - 1)

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsTaxonomySheet.GetParentNodeID", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : The node depth : 1 = class, 2 = continent, 3 = sub-region, 4 = country.
'-- Invoked       : Me>FillTaxonomyTree, >GetDisplayNodeID, >GetNodeCounts ; ufMapsInfos>PopulateCodeSpaceTree, >PopulateTaxonomyTree
'-- Args          : sNodeID - the node ID
'----------------------------------------------------------
Public Function GetNodeDepth(ByVal sNodeID As String) As Integer

    On Error GoTo ErrH:

    If Len(sNodeID) = 0 Then Exit Function
    GetNodeDepth = UBound(Split(sNodeID, ThisWorkbook.PROJECTFIELDSPLITTER)) + 1

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsTaxonomySheet.GetNodeDepth", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : The node's ancestor IDs, root first, the node itself excluded.
'                   "1|150|155|276" -> "1", "1|150", "1|150|155".
'-- Prerequisites : none
'-- Invoked       : Me>GetNodeCounts ; mxMapsCodeSpacesSheet>GetSectorsTypeForTerritory, >TerritoryAndAncestors ;
'                   ufMapsInfos>PopulateCodeSpaceTree
'-- Args          : sNodeID - the node ID
'-- Returns       : a Collection of node IDs (empty for a root)
'----------------------------------------------------------
Public Function GetNodeAncestors(ByVal sNodeID As String) As Collection

    On Error GoTo ErrH:

Dim asSegments() As String
Dim i            As Long
Dim sAncestor    As String

    Set GetNodeAncestors = New Collection
    If Len(sNodeID) = 0 Then Exit Function

    asSegments = Split(sNodeID, ThisWorkbook.PROJECTFIELDSPLITTER)
    For i = LBound(asSegments) To UBound(asSegments) - 1
        sAncestor = sAncestor _
            & IIf(Len(sAncestor) = 0, vbNullString, ThisWorkbook.PROJECTFIELDSPLITTER) _
            & asSegments(i)
        GetNodeAncestors.Add sAncestor
    Next i

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsTaxonomySheet.GetNodeAncestors", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Whether two taxonomy nodes lie on one line of descent : the same node, or one an
'                   ancestor of the other
'-- Prerequisites : none - a comparison of paths, the taxonomy sheet is not read
'-- Invoked       : mxMapsSourcesSearch>NarrowKeysByCodeSpace ; ufMapsInfos>IsCodeSpaceReachableAt
'-- Args          : sNodeA, sNodeB - two node IDs, materialized paths ("1|150|155|250")
'-- Returns       : False when either is empty
'-- N.B           : compared segment by segment, never as raw prefixes : "1|15" is not an ancestor of
'                   "1|150"
'----------------------------------------------------------
Public Function AreOnSameLineage(ByVal sNodeA As String, ByVal sNodeB As String) As Boolean

    On Error GoTo ErrH:

Dim sSep As String

    If Len(sNodeA) = 0 Or Len(sNodeB) = 0 Then Exit Function

    sSep = ThisWorkbook.PROJECTFIELDSPLITTER
    If sNodeA = sNodeB Then
        AreOnSameLineage = True
    ElseIf Left$(sNodeB, Len(sNodeA) + Len(sSep)) = sNodeA & sSep Then
        AreOnSameLineage = True
    ElseIf Left$(sNodeA, Len(sNodeB) + Len(sSep)) = sNodeB & sSep Then
        AreOnSameLineage = True
    End If

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsTaxonomySheet.AreOnSameLineage", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Drops the nodes cache (use after editing the taxonomy sheet)
'-- Invoked       : -
'----------------------------------------------------------
Public Sub ClearCache()
    Set cdctNodes = Nothing
    Set coTaxonomyWorkbook = Nothing
End Sub

'----------------------------------------------------------
'-- Purpose       : The taxonomy node a source belongs to : its own ID, or the
'                   "other maps" class when it is untagged or points to an unknown
'                   node. Guarantees every source is reachable through the tree.
'-- Prerequisites : none
'-- Invoked       : mxMapsSourcesSearch>BuildSourcesIndex
'-- Args          : sSourceTaxonomyID - the source's raw Map taxonomy ID setting
'-- Returns       : a node ID that exists in the taxonomy
'----------------------------------------------------------
Public Function GetSourceNodeID(ByVal sSourceTaxonomyID As String) As String
    On Error GoTo ErrH:
    If Me.NodeExists(sSourceTaxonomyID) Then
        GetSourceNodeID = sSourceTaxonomyID
    Else
        GetSourceNodeID = csNODE_OTHERMAPS
    End If
    Exit Function
ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsTaxonomySheet.GetSourceNodeID", Err.Description, Erl
End Function

'----------------------------------------------------------
'-- Purpose       : Fills two count dictionaries over the whole structural tree (down
'                   to the display depth, empty parents included), plus the synthetic
'                   root : dctOwn = maps whose display node is the node ; dctCumulative
'                   = maps at or below it. Own and cumulative differ only on nodes that
'                   have both direct maps and children.
'-- Prerequisites : the taxonomy sheet is readable
'-- Invoked       : ufMapsInfos>PopulateTaxonomyTree, >RefreshTaxonomyCounts
'-- Args          : dctOwn         - out : node ID -> own-level map count
'                   dctCumulative  - out : node ID -> cumulative map count
'                   bOnlyAvailableMaps - must mirror the caller's own filter
'                   dctFilter          - the catalogue filter : the counts follow it, or the tree
'                                        announces maps the filtered list does not show
'                   bWithSourcesGroups - True (def.) = couples count too ; must mirror what the
'                                        caller's list offers, for the same reason
'----------------------------------------------------------
Public Sub GetNodeCounts(ByRef dctOwn As gpcDictionary, _
    ByRef dctCumulative As gpcDictionary, _
    Optional ByVal bOnlyAvailableMaps As Boolean = True, _
    Optional ByRef dctFilter As gpcDictionary, _
    Optional ByVal bWithSourcesGroups As Boolean = True)
    
    On Error GoTo ErrH:

Dim cTaxoIDs  As Collection
Dim vNodeID     As Variant
Dim vTaxoID     As Variant
Dim vAncestor   As Variant
Dim sNodeID     As String
Dim sDisp       As String

    Set dctOwn = New gpcDictionary
    Set dctCumulative = New gpcDictionary
    If cdctNodes Is Nothing Then LoadTaxonomyNodes

'---- Seeds every geographic node down to the display depth at zero (root excluded)
    For Each vNodeID In cdctNodes.Keys
        sNodeID = CStr(vNodeID)
        If sNodeID <> csNODE_ROOT Then
            If Me.GetNodeDepth(sNodeID) <= ciTREE_MAXDEPTH Then
                dctOwn.Add sNodeID, 0
                dctCumulative.Add sNodeID, 0
            End If
        End If
    Next

'---- Each map bumps its display node (own) then that node and every ancestor (cumulative)
    Set cTaxoIDs = ThisWorkbook.Maps.GetAvailableMapSourcesTaxonomyIDs(bOnlyAvailableMaps, dctFilter, bWithSourcesGroups)
    For Each vTaxoID In cTaxoIDs
        sDisp = Me.GetDisplayNodeID(CStr(vTaxoID))
        IncrementNodeCount dctOwn, sDisp
        IncrementNodeCount dctCumulative, sDisp
        For Each vAncestor In Me.GetNodeAncestors(sDisp)
            IncrementNodeCount dctCumulative, CStr(vAncestor)
        Next
    Next

'---- Synthetic root : owns nothing, cumulates every available map
    dctOwn.Add csNODE_ROOT, 0
    dctCumulative.Add csNODE_ROOT, cTaxoIDs.Count

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsTaxonomySheet.GetNodeCounts", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Adds one to a node's count, creating the entry if needed.
'-- Invoked       : Me>GetNodeCounts
'----------------------------------------------------------
Private Sub IncrementNodeCount(ByRef dctCounts As gpcDictionary, ByVal sNodeID As String)
    
    On Error GoTo ErrH:
    
    If dctCounts.Exists(sNodeID) Then
        dctCounts(sNodeID) = dctCounts(sNodeID) + 1
    Else
        dctCounts.Add sNodeID, 1
    End If
    
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsTaxonomySheet.IncrementNodeCount", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : The display node a taxonomy ID maps to : itself when within the
'                   display depth, else its ancestor truncated to that depth. Country
'                   IDs (depth 4) thus fold into their sub-region (depth 3).
'-- Prerequisites : none
'-- Invoked       : Me>GetNodeCounts ; mxMapsSourcesSearch>BuildSourcesIndex
'-- Args          : sNodeID - the taxonomy node ID
'-- Returns       : the display node ID
'----------------------------------------------------------
Public Function GetDisplayNodeID(ByVal sNodeID As String) As String

    On Error GoTo ErrH:

Dim asSeg() As String
Dim i       As Long
Dim sOut    As String

    If Me.GetNodeDepth(sNodeID) <= ciTREE_MAXDEPTH Then GetDisplayNodeID = sNodeID: Exit Function

    asSeg = Split(sNodeID, ThisWorkbook.PROJECTFIELDSPLITTER)
    For i = 0 To ciTREE_MAXDEPTH - 1
        sOut = sOut & IIf(i = 0, vbNullString, ThisWorkbook.PROJECTFIELDSPLITTER) & asSeg(i)
    Next
    GetDisplayNodeID = sOut

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsTaxonomySheet.GetDisplayNodeID", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Every taxonomy node ID (root excluded), for selector UIs.
'-- Prerequisites : none
'-- Invoked       : Me>FillTaxonomyTree
'-- Returns       : a Collection of node IDs
'----------------------------------------------------------
Public Function GetNodeIDs() As Collection

    On Error GoTo ErrH:

Dim vNodeID As Variant

    If cdctNodes Is Nothing Then LoadTaxonomyNodes
    Set GetNodeIDs = New Collection
    For Each vNodeID In cdctNodes.Keys
        If CStr(vNodeID) <> csNODE_ROOT Then GetNodeIDs.Add CStr(vNodeID)
    Next

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsTaxonomySheet.GetNodeIDs", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Fills a tree view with the taxonomy : a synthetic root, expanded, then every node
'                   depth by depth down to iMaxDepth, collapsed
'-- Prerequisites : the tree view comes empty and bound to its form's container (TreeControl) : the caller
'                   creates it, binds it and clears it (NodesClear), in that order
'-- Invoked       : ufAddNewMapSource>PopulateTaxonomySelector ; ufTaxonomyNodePicker>UserForm_Activate
'-- Args          : oTree     - the tree view to fill ; it is cleared first
'                   iMaxDepth - the deepest depth shown (4 : class -> country, the sheet's full depth)
'-- N.B           : shared by the forms that show the taxonomy : each keeps what is its own - the
'                   container, the NodeSelected event, the teardown
'----------------------------------------------------------
Public Sub FillTaxonomyTree(ByRef oTree As gpcTreeView, ByVal iMaxDepth As Integer)

    On Error GoTo ErrH:

Dim cNodeIDs    As Collection
Dim vNodeID     As Variant
Dim oNode       As gpcTreeNode
Dim sNodeID     As String
Dim iDepth      As Integer

    Set cNodeIDs = Me.GetNodeIDs

'---- Synthetic root, expanded so the classes are visible
    Set oNode = oTree.AddRoot(Me.RootNodeID, Me.GetNodeLabel(Me.RootNodeID))
    oNode.Expanded = True

'---- Every node depth by depth (class -> country), collapsed
    For iDepth = 1 To iMaxDepth
        For Each vNodeID In cNodeIDs
            sNodeID = CStr(vNodeID)
            If Me.GetNodeDepth(sNodeID) = iDepth Then
                If iDepth = 1 Then
                    Set oNode = oTree.Nodes(Me.RootNodeID).AddChild(sNodeID, Me.GetNodeLabel(sNodeID))
                Else
                    Set oNode = oTree.Nodes(Me.GetParentNodeID(sNodeID)).AddChild(sNodeID, Me.GetNodeLabel(sNodeID))
                End If
                oNode.Expanded = False
            End If
        Next vNodeID
    Next iDepth

    oTree.Refresh

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsTaxonomySheet.FillTaxonomyTree", Err.Description, Erl

End Sub

