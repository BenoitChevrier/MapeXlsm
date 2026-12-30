VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} ufMapsInfos 
   Caption         =   "Choisir une carte"
   ClientHeight    =   11010
   ClientLeft      =   100
   ClientTop       =   420
   ClientWidth     =   20650
   OleObjectBlob   =   "ufMapsInfos.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "ufMapsInfos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'******************************************************************************
' MapeXlsm project - (c) B. Chevrier
' SPDX-License-Identifier: LicenseRef-MapeXlsm-1.1
' Licensed under the MapeXlsm License 1.1
' https://mapexlsm.fr/licence
' Third-party notices : see the NOTICE file
'******************************************************************************

'------------------------------------------------------------------------------
'
' Class name    : ufMapsInfos
' Purpose       : Displays map settings and sectors
'
'------------------------------------------------------------------------------


'--------------------------------------
' Properties
'--------------------------------------
' UfI18nID                              peI18N_CONTAINER_NAMES              Read Only   : uf as peI18N_CONTAINER_NAME
'--------------------------------------

'--------------------------------------
' Events (UserForm)
'--------------------------------------
' Private UserForm_Initialize         ()                                                : uf initialization
' Private UserForm_Activate           ()                                                : uf activation : sets the captions, builds the taxonomy and selector trees
' Private UserForm_QueryClose         (Cancel As Integer, CloseMode As Integer)         : uf closing : applies the chosen action (activate / modify / add map)
' Private UserForm_Terminate          ()                                                : uf termination (no-op)
'--------------------------------------

'--------------------------------------
' Events (Controls)
'--------------------------------------
' Private coMapsTrvw_NodeSelected     (ByVal oNode As gpcTreeNode)                      : a map (source or couple) selected : loads its settings and the sectors tree
' Private CTxBox_CSpSrch_Change       ()                                                : code-space search typed : rebuilds that selector
' Private CmdBtn_ChsnMap_Click        ()                                                : 'choose' button : closes the form
' Private CmdBtn_ClrFltr_Click        ()                                                : 'Show all' : drops every filter and rebuilds the panel
' Private coCdSpTrvw_NodeCheckChanged (ByVal oNode As gpcTreeNode)                      : a code referential was (un)ticked
' Private coCdSpTrvw_NodeExpandChanged (ByVal oNode As gpcTreeNode)                     : keeps the expand state the user set
' Private coProjTrvw_NodeCheckChanged (ByVal oNode As gpcTreeNode)                      : a projection was (un)ticked
' Private coTxonmyTrvw_NodeExpandChanged (ByVal oNode As gpcTreeNode)                   : a node was expanded/collapsed ; replays the selection when it is the selected node
' Private coTxonmyTrvw_NodeSelected   (ByVal oNode As gpcTreeNode)                      : a taxonomy node was selected
' Private coLibrTrvw_NodeCheckChanged (ByVal oNode As gpcTreeNode)                      : a library was (un)ticked
' Private coSrceTrvw_NodeCheckChanged (ByVal oNode As gpcTreeNode)                      : a source provider was (un)ticked
'--------------------------------------

'--------------------------------------
' Methods
'--------------------------------------
' Private DisplayTree                 () As Boolean                                     : builds and displays the sectors tree (gpcTreeView)
' Private ReleaseTree                 (ByVal oTree As gpcTreeView)                      : clears a tree and unhooks its frame, before it is replaced or dropped
' Private PopulateTaxonomyTree        (ByVal bOnlyAvailable As Boolean)                 : builds the taxonomy navigation tree
' Private TaxonomyNodeCaption         (ByRef oTxonmySht As mxMapsTaxonomySheet, _
'                                      ByVal sNodeID As String, _
'                                      ByVal bExpanded As Boolean) As String            : a taxonomy node caption
' Private GetText                     (ByVal sText As String)                           : wrapper for Maps>GetText i18n function
' Private RefreshSourceInfosAndTreeView()                                               : refreshes the settings listbox, button and tree per the pending action
' Private PopulateCodeSpaceTree       ()                                                : (Re)builds the code-space selector, territory > sectors type > code space, from what is still reachable
' Private AddCodeSpaceTerritoryNode   (ByVal oParent As gpcTreeNode, _
'                                      ByVal sTerritory As String, ...)                 : one territory (bold), its sectors types, then its child territories
' Private AddCodeSpaceTypeNode        (ByVal oParent As gpcTreeNode, _
'                                      ByVal sSectorsType As String, ...)              : one sectors type and its reachable code spaces
' Private AddCodeSpaceTreeNode        (ByVal oParent As gpcTreeNode, _
'                                      ByVal sKey As String, _
'                                      ByVal sCaption As String) As gpcTreeNode         : a root or a child node of the code-space selector, with its expand state ; Nothing when the search hides it
' Private MarkCodeSpaceSearch         (ByVal sSearch As String)                         : from the full tree, the keys a search shows and the ticks it hides
' Private MarkCodeSpaceBranch         (ByVal oNode As gpcTreeNode)                      : marks a node and all that sits under it as shown
' Private CodeSpaceChildTerritories   (ByVal dctTerritories As gpcDictionary, _
'                                      ByVal sParent As String) As Collection           : the shown territories hanging under one, by label
' Private CodeSpaceOfNode             (ByVal oNode As gpcTreeNode) As String            : the code space a leaf carries ; "" for any other node
' Private CodeSpaceTickOfNode         (ByVal oNode As gpcTreeNode) As String            : the tick a leaf stands for - its space, scoped to its type's territory
' Private IsCodeSpaceReachableAt      (ByVal dctSpaceNodes As gpcDictionary, _
'                                      ByVal sSpace As String, _
'                                      ByVal sTerritory As String) As Boolean            : whether a reachable source carries the space on the territory's line of descent
' Private ReadCheckedCodeSpaces       () As Collection                                  : the ticks of the selector, each once - the filter's code-space values
' Private SyncCodeSpaceTwins          (ByVal oNode As gpcTreeNode)                      : ticks or unticks every leaf of the same tick (space and territory)
' Private IsUnderCodeSpaceNode        (ByVal oNode As gpcTreeNode, _
'                                      ByVal oAncestor As gpcTreeNode) As Boolean       : True when a node is, or sits below, another
' Private PopulateProjectionTree      ()                                                : (Re)builds the projection selector tree from what is still reachable
' Private PopulateLibraryTree         ()                                                : (Re)builds the library selector from what is still reachable
' Private PopulateSourceTree          ()                                                : (Re)builds the source selector from what is still reachable
' Private PopulateAllSelectorTrees    ()                                                : rebuilds the three selector trees
' Private ReadCheckedLeaves           (ByRef oTree As gpcTreeView) As Collection        : the checked leaves of a selector tree, as filter values
' Private RefreshSourcesList          ()                                                : rebuilds the maps tree (sources, their couples) from the current filter, keeping the selected node
' Private SelectedMapKey              () As String                                      : the key of the selected map ; "" for none or a header
' Private ListsCouples                () As Boolean                                     : whether couples are offered (ADDMAP) - the list and the counts both read it
' Private ClearSourceSelection        ()                                                : empties the settings, the sectors tree, the scratch map and the pre-armed slots
' Private RefreshTaxonomyCounts       ()                                                : recomputes the taxonomy counts and rewrites the node captions in place
' Private SelectorScopeFilter         () As gpcDictionary                               : the filter the selectors reason on
'--------------------------------------

Option Explicit
Option Base 1

'----- Class variables
Private coTrvw                          As gpcTreeView
Private WithEvents coTxonmyTrvw         As gpcTreeView
Attribute coTxonmyTrvw.VB_VarHelpID = -1
Private WithEvents coCdSpTrvw           As gpcTreeView
Attribute coCdSpTrvw.VB_VarHelpID = -1
Private WithEvents coProjTrvw           As gpcTreeView
Attribute coProjTrvw.VB_VarHelpID = -1
Private WithEvents coLibrTrvw           As gpcTreeView
Attribute coLibrTrvw.VB_VarHelpID = -1
Private WithEvents coSrceTrvw           As gpcTreeView
Attribute coSrceTrvw.VB_VarHelpID = -1
Private WithEvents coMapsTrvw           As gpcTreeView
Attribute coMapsTrvw.VB_VarHelpID = -1

Private cmxMpSrcSht                     As mxMapSourceSheet
Private cmxScratchMap                   As mxMap 'owned scratch map of the clicked source : SourceSheetForNewMap>Parent is reset by others

'-- Raised while RefreshSourcesList puts back the row it kept : the Click it fires must not rebuild what already describes that row
Private cbRestoringSelection            As Boolean

'-- The code-space selector's display state, which outlives its rebuilds (the tree is rebuilt on every
'   tick of another selector) : the expand states the user set, by node key ; the keys the search
'   shows, Nothing when no search is typed ; the ticked spaces the search hides, which the query keeps
Private cdctCdSpExpanded                As gpcDictionary
Private cdctCdSpShown                   As gpcDictionary
Private cdctCdSpHiddenTicks             As gpcDictionary
'-- Code-space selector : sectors type -> the territory its ticks are scoped to ("" = none), filled by
'   PopulateCodeSpaceTree. A tick is the pair (space, territory), never the space alone
Private cdctCdSpTypeTerritory           As gpcDictionary

Private csMapLabel                      As String
Private cbAreGroupsStatic               As Boolean

Private cbOnlyAvailable                 As Boolean
Private cdctOwnCounts                   As gpcDictionary
Private cdctCumulCounts                 As gpcDictionary
'-- The catalogue query of this panel : one object, alive for the whole session of the form. The
'   taxonomy tree writes its attribute into it, the selectors of the panel will write theirs
Private cdctFilter                      As gpcDictionary

'----- Class constants
Private Const ciGRP_ID                  As Integer = 1
Private Const ciGRP_SHORTLABEL          As Integer = 2
Private Const ciGRP_LONGLABEL           As Integer = 3

Private Const ciTREE_EXPANDED_MAX As Long = 100

'-- Code-space selector node keys (keys are unique in a gpcTreeView) : a code space may sit under
'   several sectors types, so a leaf key carries its sectors type, and the space is read back
'   from after the last separator
Private Const csCDSP_KEY_TERRITORY      As String = "T:"
Private Const csCDSP_KEY_TYPE           As String = "L:"
Private Const csCDSP_KEY_SPACE          As String = "S:"
Private Const csCDSP_KEY_UNCLASSIFIED   As String = "U"
'-- the node gathering a territory's own sectors types when sub-territories sit beside them
Private Const csCDSP_KEY_WHOLE          As String = "W:"
Private Const csCDSP_KEY_SEPARATOR      As String = ":"

'-- Code-space selector : the taxonomy depths always shown above a shown territory - the world (1) and the
'   continent (2), coding or not. Sub-regions (3) appear only when they code something themselves
Private Const ciCDSP_SKELETON_DEPTH     As Integer = 2

'-- Maps tree : a source the selected taxonomy node does not list, shown only to hold its couples, is
'   keyed with this prefix - a header, never a choice
Private Const csMAPS_KEY_HEADER         As String = "H:"


'----------------------------------------------------------
' Properties
'----------------------------------------------------------

Public Property Get UfI18nID() As peI18N_CONTAINER_NAMES
    UfI18nID = peI18N_CONTAINER_NAME_UFMAPINFOS
End Property


'----------------------------------------------------------
' Events (UserForm)
'----------------------------------------------------------

Private Sub UserForm_Initialize()

    On Error GoTo ErrH:
    
    ThisWorkbook.Maps.SourceSheetForNewMap.ResetNewMapVariables 'Resets ThisWorkBook.Maps.SourceSheetForNewMap
    Set cmxMpSrcSht = ThisWorkbook.Maps.SourceSheetForNewMap
    
    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, Me.Name & ".UserForm_Initialize", Err.Description, Erl

End Sub

Private Sub UserForm_Activate()

    On Error GoTo ErrH:

Dim bOnlyAvailable As Boolean

'---- Panel titles
    Me.LabelC_TaxoTre.Caption = GetText("UFM_UFMINFOS_CTL_CPTN_TAXONOMYTREE")
    Me.LabelC_MapsLst.Caption = GetText("UFM_UFMINFOS_CTL_CPTN_MAPSLIST")
    Me.LabelC_MapStgs.Caption = GetText("UFM_UFMINFOS_CTL_CPTN_MAPSETTINGS")
    Me.LabelC_MapCntn.Caption = GetText("UFM_UFMINFOS_CTL_CPTN_MAPCONTENT")
    Me.LabelC_CdSpTre.Caption = GetText("UFM_UFMINFOS_CTL_CPTN_CODESPACETREE")
    Me.LabelC_ProjTre.Caption = GetText("UFM_UFMINFOS_CTL_CPTN_PROJECTIONTREE")
    Me.LabelC_LibrTre.Caption = GetText("UFM_UFMINFOS_CTL_CPTN_LIBRARYTREE")
    Me.LabelC_SrceTre.Caption = GetText("UFM_UFMINFOS_CTL_CPTN_SOURCETREE")
    
    Me.CmdBtn_ClrFltr.Caption = GetText("UFM_UFMINFOS_CTL_CPTN_CLEARFILTERS")
    Me.CTxBox_CSpSrch.ControlTipText = GetText("UFM_UFMINFOS_CTL_TTIP_CSPSRCH")

'---- Panel tooltips, on each panel and on its title : a frame's tooltip never shows over the
'     controls a tree creates inside it, the title's always does
    Me.FrameC_TaxoTrv.ControlTipText = GetText("UFM_UFMINFOS_CTL_TTIP_TAXONOMYTREE")
    Me.LabelC_TaxoTre.ControlTipText = Me.FrameC_TaxoTrv.ControlTipText
    Me.FrameC_LibrTrv.ControlTipText = GetText("UFM_UFMINFOS_CTL_TTIP_LIBRARYTREE")
    Me.LabelC_LibrTre.ControlTipText = Me.FrameC_LibrTrv.ControlTipText
    Me.FrameC_SrceTrv.ControlTipText = GetText("UFM_UFMINFOS_CTL_TTIP_SOURCETREE")
    Me.LabelC_SrceTre.ControlTipText = Me.FrameC_SrceTrv.ControlTipText
    Me.FrameC_CdSpTrv.ControlTipText = GetText("UFM_UFMINFOS_CTL_TTIP_CODESPACETREE")
    Me.LabelC_CdSpTre.ControlTipText = Me.FrameC_CdSpTrv.ControlTipText
    Me.FrameC_ProjTrv.ControlTipText = GetText("UFM_UFMINFOS_CTL_TTIP_PROJECTIONTREE")
    Me.LabelC_ProjTre.ControlTipText = Me.FrameC_ProjTrv.ControlTipText
    Me.FrameC_MapsLst.ControlTipText = GetText("UFM_UFMINFOS_CTL_TTIP_MAPSLIST")
    Me.LabelC_MapsLst.ControlTipText = Me.FrameC_MapsLst.ControlTipText
    Me.FrameC_TreeCtl.ControlTipText = GetText("UFM_UFMINFOS_CTL_TTIP_MAPCONTENT")
    Me.LabelC_MapCntn.ControlTipText = Me.FrameC_TreeCtl.ControlTipText
    Me.CLstBx_MapStgs.ControlTipText = GetText("UFM_UFMINFOS_CTL_TTIP_MAPSETTINGS")
    Me.LabelC_MapStgs.ControlTipText = Me.CLstBx_MapStgs.ControlTipText
    Me.CmdBtn_ClrFltr.ControlTipText = GetText("UFM_UFMINFOS_CTL_TTIP_CLEARFILTERS")


    Select Case ThisWorkbook.Maps.MapSourcePendingAction
    
        Case peFCT_MAPSHT_ACTTYPE_ACTIVATEMAPSOURCE
            Me.CmdBtn_ChsnMap.Caption = GetText("UFM_UFMINFOS_CTL_CPTN_DEACTIVATEACTIVATEMAPSRC")
            bOnlyAvailable = False
                    
        Case peFCT_MAPSHT_ACTTYPE_MODIFYMAPSOURCE
            Me.CmdBtn_ChsnMap.Caption = GetText("UFM_UFMINFOS_CTL_CPTN_MODIFYMAPSOURCE")
            bOnlyAvailable = False
    
        Case peFCT_MAPSHT_ACTTYPE_ADDMAP
            Me.CmdBtn_ChsnMap.Caption = GetText("UFM_UFMINFOS_CTL_CPTN_CHOOSEMAP")
            '-- the button's tooltip speaks for this mode only : modify and (de)activate have none
            Me.CmdBtn_ChsnMap.ControlTipText = GetText("UFM_UFMINFOS_CTL_TTIP_CHOOSEMAP")
            bOnlyAvailable = True
    
    End Select

    cbOnlyAvailable = bOnlyAvailable
    Set cdctFilter = New gpcDictionary
    PopulateTaxonomyTree cbOnlyAvailable
    PopulateAllSelectorTrees

'---- The maps tree stays empty until a taxonomy node is selected : RefreshSourcesList creates it

    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, Me.Name & ".UserForm_Activate", Err.Description, Erl

End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)

    On Error GoTo ErrH:

    Select Case True
         
'---- Case userform is closed using command button
    
    Case CloseMode = 1

        Select Case ThisWorkbook.Maps.MapSourcePendingAction
        
            Case peFCT_MAPSHT_ACTTYPE_ACTIVATEMAPSOURCE
    
                If MsgBox(Me.CmdBtn_ChsnMap.Caption & " ?", vbOKCancel + vbQuestion) = vbOK Then
                    cmxMpSrcSht.SetSettingsIsAvailableForDrawing (Not cmxMpSrcSht.GetSettingsIsAvailableForDrawing)
                    ThisWorkbook.Maps.MapsSourcesSearch.Invalidate '-- the Available attribute of this source just changed
                    RefreshSourceInfosAndTreeView
                    Cancel = 1
                Else
                    Cancel = 1
                End If
    
            Case peFCT_MAPSHT_ACTTYPE_ADDMAP
            
                'Nothing
            
            Case peFCT_MAPSHT_ACTTYPE_MODIFYMAPSOURCE
                Dim oSrcSht As Worksheet
                With ThisWorkbook.Maps
                Set .TestingMap = Nothing
                '-- the wrapper already holds the very sheet the user clicked, resolved on its full key
                '   by coMapsTrvw_NodeSelected. A codename alone answers the first homonym, user libraries
                '   first ; the name leg below stays for legacy sources
                Set oSrcSht = cmxMpSrcSht.SourceSheet
                '-- SetSheet raises #9 on an absent name : it is only reached once the sheet
                '   is known to be there, or a closed library would blow up the legacy leg
                If oSrcSht Is Nothing And Len(cmxMpSrcSht.SourceSheetName) > 0 Then
                    If .MapsSheets.SheetExistsByName(ThisWorkbook, cmxMpSrcSht.SourceSheetName) Then _
                        Set oSrcSht = .MapsSheets.SetSheet(ThisWorkbook, cmxMpSrcSht.SourceSheetName)
                End If
                '-- nowhere to be found : loud, never a #91 two lines down
                If oSrcSht Is Nothing Then _
                    Err.Raise peERR_ERRHDL_CODENBR_SHEETNOTFOUND, Me.Name & ".UserForm_QueryClose", _
                        "Map source not found : " & cmxMpSrcSht.SourceSheetCodeName & _
                        " (" & cmxMpSrcSht.SourceSheetName & ") - its library may be missing."
                '-- the working copy is made by mxMaps>ProcessMapSources, once this modal form is gone
                .BeingModifiedMapSrcKey = .MapsLibraries.MakeMapSourceKey(oSrcSht)
                End With
            
            End Select

    Case Else
    
        Select Case ThisWorkbook.Maps.MapSourcePendingAction
                
            Case peFCT_MAPSHT_ACTTYPE_ADDMAP
        
            If MsgBox(ThisWorkbook.Maps.MapsLocalizer.GetText("UFM_UFMCHOIC_MSG_TEXT_DELETEMAP"), vbOKCancel + vbQuestion) = vbOK Then
                ThisWorkbook.Maps.MapDrawingCanceled = True
                ThisWorkbook.Maps.SourceSheetForNewMap.ResetNewMapVariables
            Else
                Cancel = 1
            End If
                
        End Select
    
    End Select

    GoTo ExitSub:

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, Me.Name & ".UserForm_QueryClose", Err.Description, Erl

ExitSub:
'---- Tears the taxonomy tree down while its controls are still alive : each gpcTreeNodeUI
'     holds three WithEvents MSForms sinks, and unhooking them after Unload crashes Excel.
'     Same placement as ufMapChoice. Skipped when the close is cancelled
    If Cancel = 0 Then
        If Not coTxonmyTrvw Is Nothing Then
            coTxonmyTrvw.TerminateTree
            Set coTxonmyTrvw = Nothing
        End If
        If Not coTrvw Is Nothing Then
            coTrvw.TerminateTree
            Set coTrvw = Nothing
        End If
        If Not coMapsTrvw Is Nothing Then
            coMapsTrvw.TerminateTree
            Set coMapsTrvw = Nothing
        End If
        If Not coProjTrvw Is Nothing Then
            coProjTrvw.TerminateTree
            Set coProjTrvw = Nothing
        End If
        If Not coCdSpTrvw Is Nothing Then
            coCdSpTrvw.TerminateTree
            Set coCdSpTrvw = Nothing
        End If
        If Not coLibrTrvw Is Nothing Then
            coLibrTrvw.TerminateTree
            Set coLibrTrvw = Nothing
        End If
        If Not coSrceTrvw Is Nothing Then
            coSrceTrvw.TerminateTree
            Set coSrceTrvw = Nothing
        End If
    End If

End Sub

Private Sub UserForm_Terminate()

    On Error GoTo ErrH:

'---- Releases the scratch map of the last clicked source. It never enters ciMaps, and
'     QueryClose has often already nulled SourceSheetForNewMap.Parent : this member is the
'     only pointer that still reaches it
    If Not cmxScratchMap Is Nothing Then
        cmxScratchMap.ReleaseMap
        Set cmxScratchMap = Nothing
    End If

    If Not cmxMpSrcSht Is Nothing Then
        Set cmxMpSrcSht.Parent = Nothing
        Set cmxMpSrcSht.ParentMap = Nothing
        Set cmxMpSrcSht = Nothing
    End If

    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, Me.Name & ".UserForm_Terminate", Err.Description, Erl

End Sub


'----------------------------------------------------------
' Events (Controls)
'----------------------------------------------------------

'----------------------------------------------------------
'-- Purpose       : A map was selected in the maps tree : binds the scratch wrapper on its source, arms
'                   the groups list and group of a couple, shows its settings and its sectors tree
'-- Prerequisites : none
'-- Invoked       : gpcTreeView NodeSelected (WithEvents)
'-- Args          : oNode - the selected node ; its Key is the composite key of a source or of a
'                   sources group (couple)
'-- N.B           : a header (csMAPS_KEY_HEADER) is no map : the selection is withdrawn and the panels
'                   stay empty. gpcTreeView>SelectNodeUI is a Friend member, reached from here because
'                   withdrawing a selection has no public entry
'----------------------------------------------------------
Private Sub coMapsTrvw_NodeSelected(ByVal oNode As gpcTreeNode)

    On Error GoTo ErrH:

Dim oSelectedSheet          As Worksheet
Dim oParentMap              As mxMap
Dim avTmp(1 To 10, 1 To 2)
Dim sSourceLibraryUID       As String
Dim sSourceLibraryFolder    As String
Dim sSourceLibraryFile      As String
Dim sSourceSheetCodeName    As String
Dim sPreArmedListCode       As String
Dim sPreArmedGroupID        As String

'---- RefreshSourcesList putting back the node it kept : the panels already describe it
    If cbRestoringSelection Then Exit Sub

'---- What describes the previous click goes first : settings, sectors tree, scratch map, pre-armed slots
    ClearSourceSelection

'---- A header holds the couples of a source this node does not list : it is not a map
    If Left$(oNode.Key, Len(csMAPS_KEY_HEADER)) = csMAPS_KEY_HEADER Then
        coMapsTrvw.SelectNodeUI Nothing
        Exit Sub
    End If

'---- Initializes cmxMpSrcSht (ThisWorkbook.Maps.SourceSheetForNewMap) for the clicked source
    With ThisWorkbook.Maps
        Set oParentMap = New mxMap
        Set cmxScratchMap = oParentMap
        Set oParentMap.Parent = ThisWorkbook.Maps
        oParentMap.SheetCodeName = ActiveSheet.CodeName
        .SourceSheetForNewMap.ResetNewMapVariables
        Set cmxMpSrcSht = .SourceSheetForNewMap
        '-- the node carries the composite key : a codename alone cannot tell two libraries
        '   apart, and SourceSheetNameOf would answer for the first homonym found
        .MapsLibraries.GetMapSourceKeyComponents _
            oNode.Key, _
            sSourceLibraryUID, sSourceLibraryFolder, sSourceLibraryFile, sSourceSheetCodeName, _
            sPreArmedListCode, sPreArmedGroupID
    '-- posted on every click, empty legs included : clicking a plain source after a sources group must
    '   disarm, and an empty write is what does it - no second code path to forget
        .PreArmedGroupsListCodeName = sPreArmedListCode
        .PreArmedGroupID = sPreArmedGroupID
        '-- the exact file the user clicked : two copies of one library share a UID, so
        '   resolving on the UID alone would answer whichever was discovered first
        Set oSelectedSheet = .MapsLibraries.SheetByFullKey( _
                                sSourceLibraryUID, sSourceLibraryFolder, sSourceLibraryFile, sSourceSheetCodeName)
    End With

    With cmxMpSrcSht
        '-- the whole identity, derived from the sheet itself, cache included
        If Not oSelectedSheet Is Nothing Then .SetSourceSheetIdentity oSelectedSheet
        csMapLabel = .GetSettingsMapLabel
        cbAreGroupsStatic = .GetSettingsGroupsAreStatic
        .AreGroupsStatic = cbAreGroupsStatic
        Set .Parent = oParentMap
        Set .ParentMap = .Parent
        .SetPaddedIDLength
    End With

'---- Displays map settings
    With cmxMpSrcSht
        avTmp(1, 1) = GetText("UFM_UFMINFOS_CTL_CPTN_DESCRIPTION")
        avTmp(1, 2) = .GetSettingsMapDescription
        avTmp(2, 1) = "": avTmp(2, 2) = ""
        avTmp(3, 1) = GetText("UFM_UFMINFOS_CTL_CPTN_SOURCE")
        avTmp(3, 2) = .GetSettingsMapCreditSourceName
        avTmp(4, 1) = GetText("UFM_UFMINFOS_CTL_CPTN_LICENCE")
        avTmp(4, 2) = .GetSettingsMapCreditLicence
        avTmp(5, 1) = GetText("UFM_UFMINFOS_CTL_CPTN_SOURCEUPDATE")
        avTmp(5, 2) = .GetSettingsMapCreditSourceLastModified
        avTmp(6, 1) = "": avTmp(6, 2) = ""
        avTmp(7, 1) = GetText("UFM_UFMINFOS_CTL_CPTN_DYNGROUPINGAVAILABLE")
        avTmp(7, 2) = CStr(Not .GetSettingsGroupsAreStatic)
        avTmp(8, 1) = "": avTmp(8, 2) = ""
        avTmp(9, 1) = GetText("UFM_UFMINFOS_CTL_CPTN_PROJECTIONTYPE")
        avTmp(9, 2) = .GetSettingsProjectionType
        avTmp(10, 1) = GetText("UFM_UFMINFOS_CTL_CPTN_GCDINGAVAILABLE")
        avTmp(10, 2) = CStr(.GetSettingsGeocodingIsAvailable)
    End With

    With Me.CLstBx_MapStgs
        .Clear
        .ColumnCount = 2
        .ColumnWidths = "150 pt; 1000 pt"
        .List = avTmp
    End With

'---- Sets UForm controls aspect
    RefreshSourceInfosAndTreeView

    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, Me.Name & ".coMapsTrvw_NodeSelected", Err.Description, Erl

End Sub

Private Sub CmdBtn_ChsnMap_Click()

    On Error GoTo ErrH:

'---- No source clicked : SourceSheetForNewMap is a singleton whose three identity properties
'     survive ResetNewMapVariables, so validating here either raises (first run of the session,
'     identity still empty) or silently acts on the previous run's source. All three pending
'     actions read cmxMpSrcSht in QueryClose, hence the guard sits on the button.
    If Len(SelectedMapKey()) = 0 Then
        MsgBox GetText("UFM_UFMINFOS_MSG_TEXT_NOSOURCESELECTED"), vbExclamation
        Exit Sub
    End If

    Unload Me

    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, Me.Name & ".CmdBtn_ChsnMap_Click", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : 'Show all' : drops every filter and rebuilds the panel
'-- Prerequisites : none
'-- Invoked       : the button
'-- Args          : none
'-- N.B           : the taxonomy selection goes with the rest - the display-node attribute is one
'                   of the filter's attributes, not a thing beside it
'----------------------------------------------------------
Private Sub CmdBtn_ClrFltr_Click()

    On Error GoTo ErrH:

    Set cdctFilter = New gpcDictionary
'---- the code-space selector goes back to its opening state : no search, the user's folds forgotten.
'     Emptying the search fires its Change, which rebuilds the selector on the new filter
    Set cdctCdSpExpanded = New gpcDictionary
    Me.CTxBox_CSpSrch.Value = vbNullString
    PopulateAllSelectorTrees
    RefreshTaxonomyCounts
    RefreshSourcesList

    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, Me.Name & ".CmdBtn_ClrFltr_Click", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : The code-space search was typed : the selector is rebuilt on it
'-- Prerequisites : none
'-- Invoked       : MSForms TextBox Change
'-- Args          : none
'-- N.B           : display only - the ticks are kept, hidden ones included (see PopulateCodeSpaceTree),
'                   so the query does not move and nothing else is refreshed
'----------------------------------------------------------
Private Sub CTxBox_CSpSrch_Change()

    On Error GoTo ErrH:

    If cdctFilter Is Nothing Then Exit Sub      'before UserForm_Activate : no selector to rebuild yet

    PopulateCodeSpaceTree

    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, Me.Name & ".CTxBox_CSpSrch_Change", Err.Description, Erl

End Sub


'----------------------------------------------------------
' Objects Events
'----------------------------------------------------------

'----------------------------------------------------------
'-- Purpose       : A code referential was (un)ticked : rewrites its attribute and refreshes the rest
'-- Prerequisites : cdctFilter set
'-- Invoked       : gpcTreeView NodeCheckChanged (WithEvents)
'-- Args          : oNode - the toggled node
'-- N.B           : rebuilds the other trees, never this one - and that is not a precaution, it is
'                   the facet rule showing through : ReachableValues drops an attribute from its own
'                   computation, so this tree's content cannot have changed. Rebuilding a tree
'                   from inside its own event would tear down the node UI whose click is still on
'                   the stack
'----------------------------------------------------------
Private Sub coCdSpTrvw_NodeCheckChanged(ByVal oNode As gpcTreeNode)

    On Error GoTo ErrH:

'---- a territory or a sectors type carries no index value : checking it means taking its branch
    If Not oNode.ChildNodes Is Nothing Then oNode.SetCheckedCascade oNode.Checked
'---- ... and a tick taken at one place is taken at every place standing for it : same space, same territory
    SyncCodeSpaceTwins oNode

    ThisWorkbook.Maps.MapsSourcesSearch.SetAttributeFilter _
            cdctFilter, peFCT_MSINDX_ATTRIBT_CODESPACES, ReadCheckedCodeSpaces()
    PopulateProjectionTree
    PopulateLibraryTree
    PopulateSourceTree
    RefreshTaxonomyCounts
    RefreshSourcesList

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, Me.Name & ".coCdSpTrvw_NodeCheckChanged", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : A node of the code-space selector was expanded/collapsed : its state is kept, so that
'                   the next rebuild gives it back
'-- Prerequisites : none
'-- Invoked       : gpcTreeView NodeExpandChanged (WithEvents)
'-- Args          : oNode - the toggled node
'-- N.B           : not under a search : the search opens everything, and what the user folds there is a
'                   glance, not a choice to keep
'----------------------------------------------------------
Private Sub coCdSpTrvw_NodeExpandChanged(ByVal oNode As gpcTreeNode)

    On Error GoTo ErrH:

    If cdctCdSpShown Is Nothing Then cdctCdSpExpanded(oNode.Key) = oNode.Expanded

    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, Me.Name & ".coCdSpTrvw_NodeExpandChanged", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : A projection was (un)ticked : rewrites its attribute and refreshes the rest
'-- Prerequisites : cdctFilter set
'-- Invoked       : gpcTreeView NodeCheckChanged (WithEvents)
'-- Args          : oNode - the toggled node
'-- N.B           : twin of coCdSpTrvw_NodeCheckChanged - same rule, mirrored
'----------------------------------------------------------
Private Sub coProjTrvw_NodeCheckChanged(ByVal oNode As gpcTreeNode)

    On Error GoTo ErrH:

    If Not oNode.ChildNodes Is Nothing Then oNode.SetCheckedCascade oNode.Checked

    ThisWorkbook.Maps.MapsSourcesSearch.SetAttributeFilter _
        cdctFilter, peFCT_MSINDX_ATTRIBT_PROJECTION, ReadCheckedLeaves(coProjTrvw)
    PopulateCodeSpaceTree
    PopulateLibraryTree
    PopulateSourceTree
    RefreshTaxonomyCounts
    RefreshSourcesList

    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, Me.Name & ".coProjTrvw_NodeCheckChanged", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : A node was expanded/collapsed : rewrites its count (cumulative <-> own) before the tree
'                   re-renders, and replays the selection when the toggled node is the selected one
'-- Invoked       : gpcTreeView NodeExpandChanged (WithEvents)
'-- Args          : oNode - the toggled node
'-- N.B           : what a node lists depends on its expand state (a collapsed node with children lists
'                   nothing), so expanding the selected node must list again. A double-click lands here :
'                   its first click selected the node while still collapsed, and nothing else replays it
'----------------------------------------------------------
Private Sub coTxonmyTrvw_NodeExpandChanged(ByVal oNode As gpcTreeNode)

    On Error GoTo ErrH:

    oNode.Caption = TaxonomyNodeCaption(ThisWorkbook.Maps.MapsTaxonomySheet, oNode.Key, oNode.Expanded)

    If oNode Is coTxonmyTrvw.SelectedNode Then coTxonmyTrvw_NodeSelected oNode

    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, Me.Name & ".coTxonmyTrvw_NodeExpandChanged", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : A taxonomy node was selected : reloads the sources list with themaps sitting at or below that node
'-- Prerequisites : cbOnlyAvailable set by UserForm_Activate
'-- Invoked       : gpcTreeView NodeSelected (WithEvents) ; Me>coTxonmyTrvw_NodeExpandChanged
'-- Args          : oNode - the selected taxonomy node (its Key is the node ID)
'----------------------------------------------------------
Private Sub coTxonmyTrvw_NodeSelected(ByVal oNode As gpcTreeNode)

    On Error GoTo ErrH:

Dim cNode As Collection

'---- A collapsed node with children reveals nothing ; expanded nodes and leaves
'     (sub-regions : no deeper display level) list their own-level maps
    If Not (oNode.Expanded Or oNode.ChildNodes Is Nothing) Then
    '-- the attribute is cleared, never left standing : the filter outlives this click, and a stale node would keep narrowing every later query
        ThisWorkbook.Maps.MapsSourcesSearch.SetAttributeFilter cdctFilter, peFCT_MSINDX_ATTRIBT_DISPLAYNODE, Nothing
        If Not coMapsTrvw Is Nothing Then coMapsTrvw.NodesClear
        ClearSourceSelection
        Exit Sub
    End If

'---- the selected node becomes the value of the display-node attribute : one object carries the whole
'     query, and the selectors will add their attributes to that very same object
    Set cNode = New Collection
    cNode.Add oNode.Key
    ThisWorkbook.Maps.MapsSourcesSearch.SetAttributeFilter cdctFilter, peFCT_MSINDX_ATTRIBT_DISPLAYNODE, cNode

'---- the selectors follow the region : choosing Europe restricts the projections to those
'     Europe actually carries. Neither of them is the tree that fired, so rebuilding them here
'     is safe
    PopulateAllSelectorTrees
    RefreshSourcesList

    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, Me.Name & ".coTxonmyTrvw_NodeSelected", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : A library was (un)ticked : rewrites its attribute and refreshes the rest
'-- Prerequisites : cdctFilter set
'-- Invoked       : gpcTreeView NodeCheckChanged (WithEvents)
'-- Args          : oNode - the toggled node
'-- N.B           : no cascade to run - the library tree is flat, every node is a leaf
'----------------------------------------------------------
Private Sub coLibrTrvw_NodeCheckChanged(ByVal oNode As gpcTreeNode)

    On Error GoTo ErrH:

    ThisWorkbook.Maps.MapsSourcesSearch.SetAttributeFilter _
        cdctFilter, peFCT_MSINDX_ATTRIBT_LIBRARY, ReadCheckedLeaves(coLibrTrvw)
    PopulateCodeSpaceTree
    PopulateProjectionTree
    PopulateSourceTree
    RefreshTaxonomyCounts
    RefreshSourcesList

    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, Me.Name & ".coLibrTrvw_NodeCheckChanged", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : A source provider was (un)ticked : rewrites its attribute and refreshes the rest
'-- Prerequisites : cdctFilter set
'-- Invoked       : gpcTreeView NodeCheckChanged (WithEvents)
'-- Args          : oNode - the toggled node
'-- N.B           : no cascade to run - the source tree is flat, every node is a leaf
'----------------------------------------------------------
Private Sub coSrceTrvw_NodeCheckChanged(ByVal oNode As gpcTreeNode)

    On Error GoTo ErrH:

    ThisWorkbook.Maps.MapsSourcesSearch.SetAttributeFilter _
        cdctFilter, peFCT_MSINDX_ATTRIBT_SOURCE, ReadCheckedLeaves(coSrceTrvw)
    PopulateCodeSpaceTree
    PopulateProjectionTree
    PopulateLibraryTree
    RefreshTaxonomyCounts
    RefreshSourcesList

    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, Me.Name & ".coSrceTrvw_NodeCheckChanged", Err.Description, Erl

End Sub


'----------------------------------------------------------
' Methods
'----------------------------------------------------------

'----------------------------------------------------------
'-- Purpose       : Builds the sectors tree in a gpcTreeView : root = map label, then group
'                   nodes (level 0) and sector nodes (level >= 1), sorted alphabetically.
'-- Prerequisites : avSectorsGroups must be defined.
'-- Invoked       : Me>RefreshSourceInfosAndTreeView
'-- Args          : none
'-- Returns       : True
'----------------------------------------------------------
Private Function DisplayTree() As Boolean

    On Error GoTo ErrH:

Dim dctColl           As gpcDictionary
Dim c                 As Collection
Dim oRootNode         As gpcTreeNode
Dim oNode             As gpcTreeNode
Dim avSectorsGroups()
Dim avGroupedIDs()    As Variant
Dim vDctItem          As Variant, vCollItem As Variant
Dim sRootLabel        As String
Dim sParentKey        As String, sNodeKey As String
Dim iLvl              As Integer
Dim i                 As Long
'For those constants see ceARR_MAPSRC_COL_SCTRSIDS enum in mxMapSourceSheet
Const iGROUPEDID      As Integer = 1
Const iGROUPID        As Integer = 2
Const iPARENTNODEID   As Integer = 3
Const iLEVEL          As Integer = 4
Const iLONGLABEL      As Integer = 5


'---- Initializes TreeView properties
'     the previous tree is released first, whatever the path that leads here (Me>ReleaseTree)
    ReleaseTree coTrvw
    Set coTrvw = New gpcTreeView
    sRootLabel = csMapLabel 'Default map label
    With coTrvw
        Set .TreeControl = FrameC_TreeCtl
        Call .NodesClear
        .CheckBoxes(bTriState:=False) = False
    End With

'---- Initalizes Treeview
    
    '-- Adds root node
    Set oRootNode = coTrvw.AddRoot("Root", sRootLabel)
        
    '-- Adds groups nodes (level 0) or default group ID if no groups are defined
    avSectorsGroups = cmxMpSrcSht.GetNewMapSectorsGroupsArray ' Initializes avSectorsGroups
    If cbAreGroupsStatic Then
        For i = LBound(avSectorsGroups, 1) To UBound(avSectorsGroups, 1)
            sNodeKey = avSectorsGroups(i, ciGRP_ID)
            Set oNode = oRootNode.AddChild(sNodeKey, avSectorsGroups(i, ciGRP_SHORTLABEL))
        Next i
    Else
        sNodeKey = cmxMpSrcSht.MapIDsHandler.GetIDDefaultGroupID
        cmxMpSrcSht.GroupID = sNodeKey
        Set oNode = oRootNode.AddChild(sNodeKey, sRootLabel)
    End If
    
    '-- Adds sectors nodes (level>=1) using a dictionary of collections of nodes of a given depth level
    Set dctColl = New gpcDictionary
    avGroupedIDs = cmxMpSrcSht.GetNewMapGroupedIDs
    avGroupedIDs = fmodArraysFunctions.SortedRowsByTextColumn(avGroupedIDs, iLONGLABEL)

    '-- Above the threshold, sector nodes are born collapsed (root and groups above
    '   stay expanded : the tree opens partially folded)
    coTrvw.DefaultExpanded = _
        (UBound(avGroupedIDs, 1) - LBound(avGroupedIDs, 1) + 1) <= ciTREE_EXPANDED_MAX
    
    For i = LBound(avGroupedIDs, 1) To UBound(avGroupedIDs, 1)
        iLvl = avGroupedIDs(i, iLEVEL)
        If Not dctColl.Exists(iLvl) Then
            Set c = New Collection
            dctColl.Add iLvl, c
        End If
        dctColl(iLvl).Add Array( _
            avGroupedIDs(i, iGROUPEDID), _
            avGroupedIDs(i, iGROUPID), _
            avGroupedIDs(i, iPARENTNODEID), _
            avGroupedIDs(i, iLEVEL), _
            avGroupedIDs(i, iLONGLABEL) _
        )
    Next
    
    Dim avLevels As Variant
    avLevels = dctColl.Keys
    fmodArraysFunctions.SortVectorAscending avLevels
    
    ' Adds nodes
    For Each vDctItem In avLevels
        For Each vCollItem In dctColl(vDctItem)
            sParentKey = vCollItem(iPARENTNODEID)
            If Not sParentKey = vbNullString Then
                sNodeKey = vCollItem(iGROUPEDID)
                Set oNode = coTrvw.Nodes(sParentKey)
                oNode.AddChild sNodeKey, vCollItem(iLONGLABEL)
            End If
        Next
    Next
    
    '-- Sorts treeview in alphabetical order
    oRootNode.Sort
    
    '-- Displays treeview
    coTrvw.Refresh

'---- Returns function value and exits
    DisplayTree = True
    
    Exit Function
    
ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, Me.Name & ".DisplayTree", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Releases a tree before it is replaced or dropped : clears its nodes and rendered
'                   controls, then unhooks it from its host frame
'-- Prerequisites : none - Nothing is a no-op
'-- Invoked       : Me>>ClearSourceSelection, >DisplayTree, >PopulateTaxonomyTree,
'                   >RefreshSourceInfosAndTreeView
'-- Args          : oTree - the tree ; the caller then sets its variable to Nothing
'----------------------------------------------------------
Private Sub ReleaseTree(ByVal oTree As gpcTreeView)

    On Error GoTo ErrH:

    If oTree Is Nothing Then Exit Sub
    oTree.NodesClear
    Set oTree.TreeControl = Nothing         'unhooks the frame's Scroll from this tree

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, Me.Name & ".ReleaseTree", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Builds the taxonomy navigation tree : only the nodes leading to at
'                   least one map, down to sub-region level, each captioned with its
'                   cumulative map count. Collapsed on load.
'-- Prerequisites : ThisWorkbook.Maps.MapsTaxonomySheet resolves
'-- Invoked       : Me>UserForm_Activate
'-- Args          : bOnlyAvailable - same filter as the sources list
'----------------------------------------------------------
Private Sub PopulateTaxonomyTree(ByVal bOnlyAvailable As Boolean)

    On Error GoTo ErrH:

Dim oMpTxonmySht    As mxMapsTaxonomySheet
Dim vNodeID         As Variant
Dim oNode           As gpcTreeNode
Dim sNodeID         As String
Dim iDepth          As Integer

    Set oMpTxonmySht = ThisWorkbook.Maps.MapsTaxonomySheet
    oMpTxonmySht.GetNodeCounts cdctOwnCounts, cdctCumulCounts, bOnlyAvailable, cdctFilter, ListsCouples()
    
    ReleaseTree coTxonmyTrvw 'the previous tree released first (Me>ReleaseTree)
    Set coTxonmyTrvw = New gpcTreeView
    With coTxonmyTrvw
        Set .TreeControl = FrameC_TaxoTrv
        Call .NodesClear
        .CheckBoxes(bTriState:=False) = False
    End With

'---- Synthetic root, expanded so the two classes are visible
    Set oNode = coTxonmyTrvw.AddRoot(oMpTxonmySht.RootNodeID, _
                    TaxonomyNodeCaption(oMpTxonmySht, oMpTxonmySht.RootNodeID, True))
    oNode.Expanded = True
    oNode.Bold = (cdctCumulCounts(oMpTxonmySht.RootNodeID) > 0)

'---- Geographic nodes depth by depth : classes hang under the root, all collapsed
    For iDepth = 1 To oMpTxonmySht.TreeMaxDepth
        For Each vNodeID In cdctCumulCounts.Keys
            sNodeID = CStr(vNodeID)
            If sNodeID <> oMpTxonmySht.RootNodeID Then
                If oMpTxonmySht.GetNodeDepth(sNodeID) = iDepth Then
                    If iDepth = 1 Then
                        Set oNode = coTxonmyTrvw.Nodes(oMpTxonmySht.RootNodeID) _
                            .AddChild(sNodeID, TaxonomyNodeCaption(oMpTxonmySht, sNodeID, False))
                    Else
                        Set oNode = coTxonmyTrvw.Nodes(oMpTxonmySht.GetParentNodeID(sNodeID)) _
                            .AddChild(sNodeID, TaxonomyNodeCaption(oMpTxonmySht, sNodeID, False))
                    End If
                    oNode.Expanded = False
                    oNode.Bold = (cdctCumulCounts(sNodeID) > 0)
                End If
            End If
        Next
    Next

    coTxonmyTrvw.Refresh

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, Me.Name & ".PopulateTaxonomyTree", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : A taxonomy node caption : localized label + its count. The count is
'                   cumulative when collapsed (or for the always-total root), own-level
'                   when expanded.
'-- Invoked       : Me>coTxonmyTrvw_NodeExpandChanged, >PopulateTaxonomyTree, >RefreshTaxonomyCounts
'----------------------------------------------------------
Private Function TaxonomyNodeCaption( _
    ByRef oTxonmySht As mxMapsTaxonomySheet, _
    ByVal sNodeID As String, _
    ByVal bExpanded As Boolean) As String

    On Error GoTo ErrH:

Dim lCount As Long

    If sNodeID = oTxonmySht.RootNodeID Or Not bExpanded Then
        lCount = cdctCumulCounts(sNodeID)
    Else
        lCount = cdctOwnCounts(sNodeID)
    End If
    TaxonomyNodeCaption = oTxonmySht.GetNodeLabel(sNodeID) _
                    & IIf(lCount > 0, " (" & CStr(lCount) & ")", vbNullString)

    Exit Function
    
ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, Me.Name & ".TaxonomyNodeCaption", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Refreshes the settings listbox, the command-button caption / state and the
'                   tree, according to the pending map-source action.
'-- Prerequisites : None
'-- Invoked       : Me>coMapsTrvw_NodeSelected, >UserForm_QueryClose
'-- Args          : none
'----------------------------------------------------------
Private Sub RefreshSourceInfosAndTreeView()

    On Error GoTo ErrH:

    Select Case ThisWorkbook.Maps.MapSourcePendingAction
    
        Case peFCT_MAPSHT_ACTTYPE_ACTIVATEMAPSOURCE

            If cmxMpSrcSht.GetSettingsIsAvailableForDrawing Then
                
            'Infos listbox
                With Me.CLstBx_MapStgs
                    .Enabled = True
                    .BackColor = &H80000005
                End With
            'Command button
                Me.CmdBtn_ChsnMap.Caption = GetText("UFM_UFMINFOS_CTL_CPTN_DEACTIVATMAPSOURCE")
            'TreeView
                Me.FrameC_TreeCtl.BackColor = &H80000005
                Me.FrameC_TreeCtl.Enabled = True    'the previous source, or this one before its toggle, may have disabled it
                DisplayTree
            
            Else
                
            'Infos listbox
                With Me.CLstBx_MapStgs
                    .Enabled = False
                    .BackColor = &H8000000F
                End With
            'Command Button
                Me.CmdBtn_ChsnMap.Caption = GetText("UFM_UFMINFOS_CTL_CPTN_ACTIVATMAPSOURCE")
            'TreeView
                Me.FrameC_TreeCtl.BackColor = &H8000000F
                ReleaseTree coTrvw
                Set coTrvw = Nothing
                DisplayTree
                Me.FrameC_TreeCtl.Enabled = False
            
            End If
        
            'UForm caption
            fmodMessagesFunctions.SetFormTitle Me, Me.CmdBtn_ChsnMap.Caption
            
            Me.Repaint


        Case peFCT_MAPSHT_ACTTYPE_ADDMAP
            
            DisplayTree
        
        Case peFCT_MAPSHT_ACTTYPE_MODIFYMAPSOURCE

            DisplayTree
    
    End Select

    Exit Sub
    
ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, Me.Name & ".RefreshSourceInfosAndTreeView", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : (Re)builds the code-space selector from what is still reachable, arranged as the
'                   reference data sees the world : territory > sectors type > code space
'-- Prerequisites : cdctFilter set
'-- Invoked       : Me>coLibrTrvw_NodeCheckChanged, >coProjTrvw_NodeCheckChanged,
'                   >coSrceTrvw_NodeCheckChanged, >CTxBox_CSpSrch_Change, >PopulateAllSelectorTrees
'-- Args          : none
'-- N.B           : a tick is the pair (code space, territory) - mxMapsSourcesSearch>CodeSpaceTick : NUTS
'                   3 (the EU's statistical regions, level 3) ticked under Bulgaria asks for the maps
'                   lying on Bulgaria's line of descent, not for every NUTS 3 map
'-- N.B           : a source counts for every space it declares, at any level (attribute CODESPACES) : a
'                   map of Europe drawn from NUTS 0 to NUTS 3 codes Bulgarian districts at its level 4
'-- N.B           : one code space may sit under several sectors types : NUTS 3 codes the regions of
'                   Europe and the departments of France. It is placed under a type only where a reachable
'                   source carrying it lies on the line of descent of the type's territory
'                   (IsCodeSpaceReachableAt)
'-- N.B           : a territory hangs under its nearest shown ancestor, or at the root. The world and the
'                   continent of every shown territory are always shown (ciCDSP_SKELETON_DEPTH) ; the
'                   taxonomy's sub-regions are skipped when they code nothing themselves. Places are in
'                   bold ; a territory with both sectors types and sub-territories gathers its types under
'                   a "whole territory" node
'-- N.B           : a reachable space that the dictionary does not declare is kept, under Unclassified : a
'                   selector must never hide a source
'-- N.B           : the tree is reused and its nodes cleared, never replaced : a new gpcTreeView would
'                   leave the previous event sinks hooked. It keeps the expand states set by the user
'                   (cdctCdSpExpanded), and the ancestors of a ticked space open unless the user folded
'                   them
'-- N.B           : a typed search is display only : it shows the matching nodes with their ancestors and
'                   all that sits under them. ReadCheckedCodeSpaces keeps the ticks it hides
'                   (cdctCdSpHiddenTicks) in the query
'----------------------------------------------------------
Private Sub PopulateCodeSpaceTree()

    On Error GoTo ErrH:

Dim cValues         As Collection
Dim cUnclassified   As Collection
Dim cSpaces         As Collection
Dim cSkeleton       As Collection
Dim dctChecked      As gpcDictionary
Dim dctReachable    As gpcDictionary    'reachable code space, upper case -> the value as the index holds it
Dim dctSpaceNodes   As gpcDictionary    'reachable code space -> the taxonomy nodes of the sources carrying it
Dim dctTypeSpaces   As gpcDictionary    'sectors type -> Collection of its reachable spaces, dictionary order
Dim dctTypeSeen     As gpcDictionary    'sectors types already examined, kept or not
Dim dctTerritories  As gpcDictionary    'shown territory -> its display parent ("" = root)
Dim oNode           As gpcTreeNode
Dim oLeaf           As gpcTreeNode
Dim oAncestor       As gpcTreeNode
Dim vValue          As Variant, vType As Variant, vSpace As Variant, vTerritory As Variant, vAncestor As Variant
Dim sTerritory      As String, sAncestor As String, sSearch As String, sSpace As String
Dim iPass           As Integer, iPasses As Integer

    If coCdSpTrvw Is Nothing Then
        Set coCdSpTrvw = New gpcTreeView
        Set coCdSpTrvw.TreeControl = Me.FrameC_CdSpTrv
        coCdSpTrvw.CheckBoxes(bTriState:=False) = True
    End If
    If cdctCdSpExpanded Is Nothing Then Set cdctCdSpExpanded = New gpcDictionary

'---- the reachable spaces, every level of every source, sorted - each with the taxonomy nodes of the
'     sources carrying it
    Set dctSpaceNodes = ThisWorkbook.Maps.MapsSourcesSearch.ReachableCodeSpaceNodes(SelectorScopeFilter())
    Set cValues = New Collection
    For Each vValue In dctSpaceNodes.Keys
        cValues.Add CStr(vValue)
    Next

'---- the ticks already held by the filter, restored as each leaf is created : no lookup by key,
'     and a value that just became unreachable is simply not re-created
    Set dctChecked = New gpcDictionary
    For Each vValue In ThisWorkbook.Maps.MapsSourcesSearch.GetAttributeFilter(cdctFilter, peFCT_MSINDX_ATTRIBT_CODESPACES)
        dctChecked(CStr(vValue)) = vbNullString
    Next

    With ThisWorkbook.Maps.MapsCodeSpacesSheet

'---- the reachable spaces, split between those the dictionary declares and the others
        Set dctReachable = New gpcDictionary
        Set cUnclassified = New Collection
        For Each vValue In cValues
            If .CodeSpaceExists(CStr(vValue)) Then
                dctReachable(UCase$(CStr(vValue))) = CStr(vValue)
            Else
                cUnclassified.Add CStr(vValue)
            End If
        Next

'---- every sectors type coding at least one of them on its territory, with those spaces in dictionary
'     order ; and the territories those types sit on. A type whose spaces no reachable source carries on
'     its territory's line of descent is dropped, and its territory with it
        Set dctTypeSpaces = New gpcDictionary
        Set dctTypeSeen = New gpcDictionary
        Set dctTerritories = New gpcDictionary
        Set cdctCdSpTypeTerritory = New gpcDictionary
        For Each vValue In dctReachable.Keys
            For Each vType In .GetCodeSpaceSectorsTypes(CStr(vValue))
                If Not dctTypeSeen.Exists(CStr(vType)) Then
                    dctTypeSeen.Add CStr(vType), vbNullString
                    sTerritory = .GetSectorsTypeTerritory(CStr(vType))
                    Set cSpaces = New Collection
                    For Each vSpace In .GetSectorsTypeCodeSpaces(CStr(vType))
                        If dctReachable.Exists(CStr(vSpace)) Then
                            sSpace = dctReachable.Item(CStr(vSpace))
                            If IsCodeSpaceReachableAt(dctSpaceNodes, sSpace, sTerritory) Then cSpaces.Add sSpace
                        End If
                    Next vSpace
                    If cSpaces.Count > 0 Then
                        dctTypeSpaces.Add CStr(vType), cSpaces
                        cdctCdSpTypeTerritory(CStr(vType)) = sTerritory
                        If Len(sTerritory) > 0 Then
                            If Not dctTerritories.Exists(sTerritory) Then dctTerritories.Add sTerritory, vbNullString
                        End If
                    End If
                End If
            Next vType
        Next vValue

'---- the geographic skeleton is whole down to the continent : each shown territory brings its world and
'     its continent, coding or not - so a country never sits beside a continent. Collected first, added
'     after : the dictionary is not grown while its keys are walked
        Set cSkeleton = New Collection
        For Each vTerritory In dctTerritories.Keys
            For Each vAncestor In ThisWorkbook.Maps.MapsTaxonomySheet.GetNodeAncestors(CStr(vTerritory))
                If ThisWorkbook.Maps.MapsTaxonomySheet.GetNodeDepth(CStr(vAncestor)) <= ciCDSP_SKELETON_DEPTH Then _
                    cSkeleton.Add CStr(vAncestor)
            Next vAncestor
        Next vTerritory
        For Each vAncestor In cSkeleton
            If Not dctTerritories.Exists(CStr(vAncestor)) Then dctTerritories.Add CStr(vAncestor), vbNullString
        Next vAncestor

'---- each shown territory hangs under its nearest shown ancestor, or at the root
        For Each vTerritory In dctTerritories.Keys
            sAncestor = ThisWorkbook.Maps.MapsTaxonomySheet.GetParentNodeID(CStr(vTerritory))
            Do While Len(sAncestor) > 0
                If dctTerritories.Exists(sAncestor) Then
                    dctTerritories.Item(CStr(vTerritory)) = sAncestor
                    Exit Do
                End If
                sAncestor = ThisWorkbook.Maps.MapsTaxonomySheet.GetParentNodeID(sAncestor)
            Loop
        Next vTerritory

    End With

'---- one pass without a search ; with one, a full pass first - it tells what the search shows and
'     which ticks it hides -, then the pass the user sees
    sSearch = Trim$(CStr(Me.CTxBox_CSpSrch.Value))
    iPasses = IIf(Len(sSearch) > 0, 2, 1)
    Set cdctCdSpShown = Nothing
    Set cdctCdSpHiddenTicks = New gpcDictionary

    For iPass = 1 To iPasses

        coCdSpTrvw.NodesClear

    '-- the world's sectors types first, then the root territories, then what the dictionary lacks
        For Each vType In ThisWorkbook.Maps.MapsCodeSpacesSheet.GetSectorsTypes(vbNullString)
            If dctTypeSpaces.Exists(CStr(vType)) Then _
                AddCodeSpaceTypeNode Nothing, CStr(vType), dctTypeSpaces, dctChecked
        Next vType

        For Each vTerritory In CodeSpaceChildTerritories(dctTerritories, vbNullString)
            AddCodeSpaceTerritoryNode Nothing, CStr(vTerritory), dctTypeSpaces, dctTerritories, dctChecked
        Next vTerritory

    '-- the unclassified spaces carry no territory : their tick is the space alone
        If cUnclassified.Count > 0 Then
            Set oNode = AddCodeSpaceTreeNode(Nothing, csCDSP_KEY_UNCLASSIFIED, _
                                             GetText("UFM_UFMINFOS_CTL_VLUE_CDSPUNCLASSIFIED"))
            If Not oNode Is Nothing Then
                For Each vValue In cUnclassified
                    Set oLeaf = AddCodeSpaceTreeNode(oNode, csCDSP_KEY_SPACE & csCDSP_KEY_UNCLASSIFIED & _
                                                     csCDSP_KEY_SEPARATOR & CStr(vValue), CStr(vValue))
                    If Not oLeaf Is Nothing Then
                        If dctChecked.Exists(CStr(vValue)) Then oLeaf.Checked = peFCT_TRNODE_CHCKMDE_CHECKED
                    End If
                Next
            End If
        End If

        If iPass < iPasses Then MarkCodeSpaceSearch sSearch

    Next iPass

'---- a tick is never folded away : its ancestors open, unless the user folded them himself
    If cdctCdSpShown Is Nothing Then
        For Each oNode In coCdSpTrvw.Nodes
            If oNode.Checked = peFCT_TRNODE_CHCKMDE_CHECKED Then
                If Len(CodeSpaceOfNode(oNode)) > 0 Then
                    Set oAncestor = oNode.parentNode
                    Do While Not oAncestor Is Nothing
                        If Len(oAncestor.Key) = 0 Then Exit Do      'the tree's hidden root holder
                        If Not cdctCdSpExpanded.Exists(oAncestor.Key) Then oAncestor.Expanded = True
                        Set oAncestor = oAncestor.parentNode
                    Loop
                End If
            End If
        Next oNode
    End If

    coCdSpTrvw.Refresh

'---- the attribute is rewritten from what the tree holds : a value that left the reachable set drops out
'     of the query instead of emptying the list behind the user's back
    ThisWorkbook.Maps.MapsSourcesSearch.SetAttributeFilter _
        cdctFilter, peFCT_MSINDX_ATTRIBT_CODESPACES, ReadCheckedCodeSpaces()

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, Me.Name & ".PopulateCodeSpaceTree", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : One territory of the code-space selector : its node, in bold, its sectors types in
'                   display order, then the shown territories hanging under it
'-- Prerequisites : coCdSpTrvw set ; the dictionaries built by PopulateCodeSpaceTree
'-- Invoked       : Me>AddCodeSpaceTerritoryNode, >PopulateCodeSpaceTree
'-- Args          : oParent        - the parent node ; Nothing = a root
'                   sTerritory     - the class-1 taxonomy node ID
'                   dctTypeSpaces  - sectors type -> its reachable spaces
'                   dctTerritories - shown territory -> its display parent
'                   dctChecked     - the ticks the filter already holds
'-- N.B           : when the territory has both its own sectors types and sub-territories, its types go
'                   under a "whole territory" node (csCDSP_KEY_WHOLE) : what codes all of Europe must not
'                   read like one more European country
'-- N.B           : a node the search hides comes back Nothing, and hides everything under it (AddCodeSpaceTreeNode)
'----------------------------------------------------------
Private Sub AddCodeSpaceTerritoryNode( _
    ByVal oParent As gpcTreeNode, _
    ByVal sTerritory As String, _
    ByVal dctTypeSpaces As gpcDictionary, _
    ByVal dctTerritories As gpcDictionary, _
    ByVal dctChecked As gpcDictionary)

    On Error GoTo ErrH:

Dim oTerritory  As gpcTreeNode
Dim oTypesHost  As gpcTreeNode
Dim cOwnTypes   As Collection
Dim cChildren   As Collection
Dim vType       As Variant, vChild As Variant

    Set oTerritory = AddCodeSpaceTreeNode(oParent, csCDSP_KEY_TERRITORY & sTerritory, _
                        ThisWorkbook.Maps.MapsTaxonomySheet.GetNodeLabel(sTerritory))
    If oTerritory Is Nothing Then Exit Sub
    oTerritory.Bold = True      'a place ; its sectors types, added first, stay plain

    Set cOwnTypes = New Collection
    For Each vType In ThisWorkbook.Maps.MapsCodeSpacesSheet.GetSectorsTypes(sTerritory)
        If dctTypeSpaces.Exists(CStr(vType)) Then cOwnTypes.Add CStr(vType)
    Next vType
    Set cChildren = CodeSpaceChildTerritories(dctTerritories, sTerritory)

'---- its own sectors types : directly under it, or under its "whole territory" node when
'     sub-territories sit beside them
    Set oTypesHost = oTerritory
    If cOwnTypes.Count > 0 And cChildren.Count > 0 Then _
        Set oTypesHost = AddCodeSpaceTreeNode(oTerritory, csCDSP_KEY_WHOLE & sTerritory, _
                            GetText("UFM_UFMINFOS_CTL_VLUE_CDSPWHOLETERRITORY"))
    If Not oTypesHost Is Nothing Then
        For Each vType In cOwnTypes
            AddCodeSpaceTypeNode oTypesHost, CStr(vType), dctTypeSpaces, dctChecked
        Next vType
    End If

    For Each vChild In cChildren
        AddCodeSpaceTerritoryNode oTerritory, CStr(vChild), dctTypeSpaces, dctTerritories, dctChecked
    Next vChild

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, Me.Name & ".AddCodeSpaceTerritoryNode", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : One sectors type of the code-space selector and its reachable code spaces, each
'                   captioned by its label then its token
'-- Prerequisites : coCdSpTrvw set ; cdctCdSpTypeTerritory filled by PopulateCodeSpaceTree
'-- Invoked       : Me>AddCodeSpaceTerritoryNode, >PopulateCodeSpaceTree
'-- Args          : oParent       - the parent node ; Nothing = a root (a world-wide type)
'                   sSectorsType - the sectors type key
'                   dctTypeSpaces - sectors type -> its reachable spaces
'                   dctChecked    - the ticks the filter already holds
'-- N.B           : a leaf is ticked back from its tick - the space paired with the type's territory -,
'                   never from the space alone
'-- N.B           : a node the search hides comes back Nothing (AddCodeSpaceTreeNode)
'----------------------------------------------------------
Private Sub AddCodeSpaceTypeNode( _
    ByVal oParent As gpcTreeNode, _
    ByVal sSectorsType As String, _
    ByVal dctTypeSpaces As gpcDictionary, _
    ByVal dctChecked As gpcDictionary)

    On Error GoTo ErrH:

Dim oType       As gpcTreeNode
Dim oLeaf       As gpcTreeNode
Dim vSpace      As Variant
Dim sKey        As String, sCaption As String, sTerritory As String

    Set oType = AddCodeSpaceTreeNode(oParent, csCDSP_KEY_TYPE & sSectorsType, _
                    ThisWorkbook.Maps.MapsCodeSpacesSheet.GetSectorsTypeLabel(sSectorsType))
    If oType Is Nothing Then Exit Sub

    sTerritory = CStr(cdctCdSpTypeTerritory.Item(sSectorsType))

    For Each vSpace In dctTypeSpaces.Item(sSectorsType)
        sKey = csCDSP_KEY_SPACE & sSectorsType & csCDSP_KEY_SEPARATOR & CStr(vSpace)
        sCaption = ThisWorkbook.Maps.MapsCodeSpacesSheet.GetCodeSpaceLabel(CStr(vSpace)) & "  (" & CStr(vSpace) & ")"
        Set oLeaf = AddCodeSpaceTreeNode(oType, sKey, sCaption)
        If Not oLeaf Is Nothing Then
            If dctChecked.Exists(ThisWorkbook.Maps.MapsSourcesSearch.CodeSpaceTick(CStr(vSpace), sTerritory)) Then _
                oLeaf.Checked = peFCT_TRNODE_CHCKMDE_CHECKED
        End If
    Next vSpace

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, Me.Name & ".AddCodeSpaceTypeNode", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Adds a node to the code-space selector, at the root or under a parent, with its
'                   expand state
'-- Prerequisites : coCdSpTrvw set ; cdctCdSpExpanded set
'-- Invoked       : Me>AddCodeSpaceTerritoryNode, >AddCodeSpaceTypeNode, >PopulateCodeSpaceTree
'-- Args          : oParent  - the parent node ; Nothing = a root
'                   sKey     - the node key, unique in the tree
'                   sCaption - the caption
'-- Returns       : the new node ; Nothing when the search hides it - everything under it is then
'                   hidden too, so the caller adds nothing below
'-- N.B           : the expand state : everything open under a search ; otherwise the state the user
'                   set, or the default - roots open, the rest folded
'----------------------------------------------------------
Private Function AddCodeSpaceTreeNode( _
    ByVal oParent As gpcTreeNode, _
    ByVal sKey As String, _
    ByVal sCaption As String) As gpcTreeNode

    On Error GoTo ErrH:

    If Not cdctCdSpShown Is Nothing Then
        If Not cdctCdSpShown.Exists(sKey) Then Exit Function
    End If

    If oParent Is Nothing Then
        Set AddCodeSpaceTreeNode = coCdSpTrvw.AddRoot(sKey, sCaption)
    Else
        Set AddCodeSpaceTreeNode = oParent.AddChild(sKey, sCaption)
    End If

    If Not cdctCdSpShown Is Nothing Then
        AddCodeSpaceTreeNode.Expanded = True
    ElseIf cdctCdSpExpanded.Exists(sKey) Then
        AddCodeSpaceTreeNode.Expanded = CBool(cdctCdSpExpanded.Item(sKey))
    Else
        AddCodeSpaceTreeNode.Expanded = (oParent Is Nothing)
    End If

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, Me.Name & ".AddCodeSpaceTreeNode", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : From the full code-space tree, the keys a search shows - each node whose caption
'                   holds the text, with its ancestors and all that sits under it - and the ticks it hides
'-- Prerequisites : coCdSpTrvw holds the full tree, its ticks restored
'-- Invoked       : Me>PopulateCodeSpaceTree
'-- Args          : sSearch - the text typed, trimmed, not empty
'-- N.B           : a tick is hidden only when none of its leaves is shown : one shown twin carries it
'-- N.B           : text compare - case does not matter, accents do
'----------------------------------------------------------
Private Sub MarkCodeSpaceSearch(ByVal sSearch As String)

    On Error GoTo ErrH:

Dim dctShownTicks   As gpcDictionary
Dim oNode           As gpcTreeNode
Dim oAncestor       As gpcTreeNode
Dim sTick           As String

    Set cdctCdSpShown = New gpcDictionary

    For Each oNode In coCdSpTrvw.Nodes
        If InStr(1, oNode.Caption, sSearch, vbTextCompare) > 0 Then
            MarkCodeSpaceBranch oNode
            Set oAncestor = oNode.parentNode
            Do While Not oAncestor Is Nothing
                If Len(oAncestor.Key) = 0 Then Exit Do      'the tree's hidden root holder
                cdctCdSpShown(oAncestor.Key) = vbNullString
                Set oAncestor = oAncestor.parentNode
            Loop
        End If
    Next oNode

'---- the ticks with at least one shown leaf, then the ticked ones that have none
    Set dctShownTicks = New gpcDictionary
    For Each oNode In coCdSpTrvw.Nodes
        sTick = CodeSpaceTickOfNode(oNode)
        If Len(sTick) > 0 Then
            If cdctCdSpShown.Exists(oNode.Key) Then dctShownTicks(sTick) = vbNullString
        End If
    Next oNode

    For Each oNode In coCdSpTrvw.Nodes
        sTick = CodeSpaceTickOfNode(oNode)
        If Len(sTick) > 0 Then
            If oNode.Checked = peFCT_TRNODE_CHCKMDE_CHECKED Then
                If Not dctShownTicks.Exists(sTick) Then cdctCdSpHiddenTicks(sTick) = vbNullString
            End If
        End If
    Next oNode

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, Me.Name & ".MarkCodeSpaceSearch", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Marks a node and all that sits under it as shown by the search
'-- Prerequisites : cdctCdSpShown set
'-- Invoked       : Me>MarkCodeSpaceBranch, >MarkCodeSpaceSearch
'-- Args          : oNode - the top of the branch
'----------------------------------------------------------
Private Sub MarkCodeSpaceBranch(ByVal oNode As gpcTreeNode)

    On Error GoTo ErrH:

Dim oChild As gpcTreeNode

    cdctCdSpShown(oNode.Key) = vbNullString
    If Not oNode.ChildNodes Is Nothing Then
        For Each oChild In oNode.ChildNodes
            MarkCodeSpaceBranch oChild
        Next oChild
    End If

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, Me.Name & ".MarkCodeSpaceBranch", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : The shown territories whose display parent is sParent, sorted by label
'-- Prerequisites : none
'-- Invoked       : Me>AddCodeSpaceTerritoryNode, >PopulateCodeSpaceTree
'-- Args          : dctTerritories - shown territory -> its display parent
'                   sParent        - the parent territory ; "" = the root
'-- Returns       : a Collection of territory node IDs
'----------------------------------------------------------
Private Function CodeSpaceChildTerritories( _
    ByVal dctTerritories As gpcDictionary, _
    ByVal sParent As String) As Collection

    On Error GoTo ErrH:

Dim vTerritory  As Variant
Dim sLabel      As String
Dim bPlaced     As Boolean
Dim i           As Long

    Set CodeSpaceChildTerritories = New Collection

    For Each vTerritory In dctTerritories.Keys
        If CStr(dctTerritories.Item(CStr(vTerritory))) = sParent Then
            sLabel = ThisWorkbook.Maps.MapsTaxonomySheet.GetNodeLabel(CStr(vTerritory))
            bPlaced = False
            For i = 1 To CodeSpaceChildTerritories.Count
                If StrComp(sLabel, ThisWorkbook.Maps.MapsTaxonomySheet.GetNodeLabel( _
                        CStr(CodeSpaceChildTerritories.Item(i))), vbTextCompare) < 0 Then
                    CodeSpaceChildTerritories.Add CStr(vTerritory), Before:=i
                    bPlaced = True
                    Exit For
                End If
            Next i
            If Not bPlaced Then CodeSpaceChildTerritories.Add CStr(vTerritory)
        End If
    Next vTerritory

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, Me.Name & ".CodeSpaceChildTerritories", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : The code space a leaf of the code-space selector carries
'-- Prerequisites : none
'-- Invoked       : Me>CodeSpaceTickOfNode, >PopulateCodeSpaceTree
'-- Args          : oNode - any node of the code-space selector
'-- Returns       : the space, as the index holds it ; "" for a territory, a sectors type or a group node
'----------------------------------------------------------
Private Function CodeSpaceOfNode(ByVal oNode As gpcTreeNode) As String

    If Left$(oNode.Key, Len(csCDSP_KEY_SPACE)) = csCDSP_KEY_SPACE Then _
        CodeSpaceOfNode = Mid$(oNode.Key, InStrRev(oNode.Key, csCDSP_KEY_SEPARATOR) + 1)

End Function

'----------------------------------------------------------
'-- Purpose       : The tick a leaf of the code-space selector stands for : its space, paired with the
'                   territory of its sectors type
'-- Prerequisites : cdctCdSpTypeTerritory filled by PopulateCodeSpaceTree
'-- Invoked       : Me>MarkCodeSpaceSearch, >ReadCheckedCodeSpaces, >SyncCodeSpaceTwins
'-- Args          : oNode - any node of the code-space selector
'-- Returns       : the tick (mxMapsSourcesSearch>CodeSpaceTick) ; "" for any node but a leaf. An
'                   unclassified leaf has no sectors type, hence no territory : its tick is the space alone
'----------------------------------------------------------
Private Function CodeSpaceTickOfNode(ByVal oNode As gpcTreeNode) As String

    On Error GoTo ErrH:

Dim sSpace      As String
Dim sType       As String
Dim sTerritory  As String
Dim lLastSep    As Long

    sSpace = CodeSpaceOfNode(oNode)
    If Len(sSpace) = 0 Then Exit Function

    lLastSep = InStrRev(oNode.Key, csCDSP_KEY_SEPARATOR)
    sType = Mid$(oNode.Key, Len(csCDSP_KEY_SPACE) + 1, lLastSep - Len(csCDSP_KEY_SPACE) - 1)
    If cdctCdSpTypeTerritory.Exists(sType) Then sTerritory = CStr(cdctCdSpTypeTerritory.Item(sType))

    CodeSpaceTickOfNode = ThisWorkbook.Maps.MapsSourcesSearch.CodeSpaceTick(sSpace, sTerritory)

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, Me.Name & ".CodeSpaceTickOfNode", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Whether a reachable source carries a code space on a territory's line of descent
'-- Prerequisites : none
'-- Invoked       : Me>PopulateCodeSpaceTree
'-- Args          : dctSpaceNodes - code space -> the taxonomy nodes of the reachable sources carrying it
'                   sSpace        - the code space
'                   sTerritory    - the territory ; "" = no territory, the space anywhere
'-- Returns       : True when one of those sources sits on the territory, above it or below it
'----------------------------------------------------------
Private Function IsCodeSpaceReachableAt( _
    ByVal dctSpaceNodes As gpcDictionary, _
    ByVal sSpace As String, _
    ByVal sTerritory As String) As Boolean

    On Error GoTo ErrH:

Dim dctNodes    As gpcDictionary
Dim vNode       As Variant

    If Not dctSpaceNodes.Exists(sSpace) Then Exit Function
    Set dctNodes = dctSpaceNodes.Item(sSpace)

    If Len(sTerritory) = 0 Then
        IsCodeSpaceReachableAt = (dctNodes.Count > 0)
        Exit Function
    End If

    For Each vNode In dctNodes.Keys
        If ThisWorkbook.Maps.MapsTaxonomySheet.AreOnSameLineage(CStr(vNode), sTerritory) Then
            IsCodeSpaceReachableAt = True
            Exit Function
        End If
    Next vNode

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, Me.Name & ".IsCodeSpaceReachableAt", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : The ticks of the selector, each once whatever the number of leaves that stand for
'                   it, the ticks the search hides included
'-- Prerequisites : none
'-- Invoked       : Me>coCdSpTrvw_NodeCheckChanged, >PopulateCodeSpaceTree
'-- Returns       : a Collection of ticks (mxMapsSourcesSearch>CodeSpaceTick) - the values of the
'                   code-space attribute of the filter
'-- N.B           : the hidden ticks are read from cdctCdSpHiddenTicks : the filter is read back from
'                   the tree, and a tick the search hides must not fall out of the query
'----------------------------------------------------------
Private Function ReadCheckedCodeSpaces() As Collection

    On Error GoTo ErrH:

Dim dctSeen As gpcDictionary
Dim oNode   As gpcTreeNode
Dim vTick   As Variant
Dim sTick   As String

    Set ReadCheckedCodeSpaces = New Collection
    If coCdSpTrvw Is Nothing Then Exit Function

    Set dctSeen = New gpcDictionary
    For Each oNode In coCdSpTrvw.Nodes
        If oNode.Checked = peFCT_TRNODE_CHCKMDE_CHECKED Then
            sTick = CodeSpaceTickOfNode(oNode)
            If Len(sTick) > 0 Then
                If Not dctSeen.Exists(sTick) Then
                    dctSeen.Add sTick, vbNullString
                    ReadCheckedCodeSpaces.Add sTick
                End If
            End If
        End If
    Next oNode

'---- ... and the ticks the search hides
    If Not cdctCdSpHiddenTicks Is Nothing Then
        For Each vTick In cdctCdSpHiddenTicks.Keys
            If Not dctSeen.Exists(CStr(vTick)) Then
                dctSeen.Add CStr(vTick), vbNullString
                ReadCheckedCodeSpaces.Add CStr(vTick)
            End If
        Next vTick
    End If

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, Me.Name & ".ReadCheckedCodeSpaces", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Gives every leaf standing for the same tick as the leaves under the toggled node - the
'                   node itself when it is a leaf - the node's new state
'-- Prerequisites : coCdSpTrvw set ; the cascade under the node already done
'-- Invoked       : Me>coCdSpTrvw_NodeCheckChanged
'-- Args          : oNode - the toggled node
'-- N.B           : twins are leaves of the same tick - same space, same territory -, never of the same
'                   space alone : NUTS 3 ticked under Bulgaria stays unticked under France
'-- N.B           : setting Checked from code repaints and raises nothing (gpcTreeNode>Checked) : no
'                   event loop, and this tree is not rebuilt from its own event
'----------------------------------------------------------
Private Sub SyncCodeSpaceTwins(ByVal oNode As gpcTreeNode)

    On Error GoTo ErrH:

Dim dctToggled  As gpcDictionary
Dim oEach       As gpcTreeNode
Dim sTick       As String

    '-- the ticks under the toggled node : each leaf is placed by walking up its parents
    Set dctToggled = New gpcDictionary
    For Each oEach In coCdSpTrvw.Nodes
        sTick = CodeSpaceTickOfNode(oEach)
        If Len(sTick) > 0 Then
            If IsUnderCodeSpaceNode(oEach, oNode) Then
                If Not dctToggled.Exists(sTick) Then dctToggled.Add sTick, vbNullString
            End If
        End If
    Next oEach
    If dctToggled.Count = 0 Then Exit Sub

    For Each oEach In coCdSpTrvw.Nodes
        sTick = CodeSpaceTickOfNode(oEach)
        If Len(sTick) > 0 Then
            If dctToggled.Exists(sTick) Then
                If oEach.Checked <> oNode.Checked Then oEach.Checked = oNode.Checked
            End If
        End If
    Next oEach

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, Me.Name & ".SyncCodeSpaceTwins", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : True when oNode is oAncestor or sits below it
'-- Prerequisites : none
'-- Invoked       : Me>SyncCodeSpaceTwins
'-- Args          : oNode     - the node to place
'                   oAncestor - the candidate ancestor
'----------------------------------------------------------
Private Function IsUnderCodeSpaceNode(ByVal oNode As gpcTreeNode, ByVal oAncestor As gpcTreeNode) As Boolean

Dim oWalk As gpcTreeNode

    Set oWalk = oNode
    Do While Not oWalk Is Nothing
        If oWalk Is oAncestor Then
            IsUnderCodeSpaceNode = True
            Exit Function
        End If
        Set oWalk = oWalk.parentNode
    Loop

End Function

'----------------------------------------------------------
'-- Purpose       : (Re)builds the projection selector tree from what is still reachable
'-- Prerequisites : cdctFilter set
'-- Invoked       : Me>coCdSpTrvw_NodeCheckChanged, >coLibrTrvw_NodeCheckChanged,
'                   >coSrceTrvw_NodeCheckChanged, >PopulateAllSelectorTrees
'-- Args          : none
'-- N.B           : grouped by conserved property, which is how the choice is framed - "I want
'                   areas respected" - and not by geometric family, which names nothing the user
'                   is after. The index attribute holds codes, so the leaf key is the code and only its
'                   caption is localized
'-- N.B           : a group node is created only once something falls into it : a selector shows
'                   what exists, never a fixed enumeration
'----------------------------------------------------------
Private Sub PopulateProjectionTree()

    On Error GoTo ErrH:

Dim cValues     As Collection
Dim dctChecked  As gpcDictionary
Dim oGroup      As gpcTreeNode
Dim oLeaf       As gpcTreeNode
Dim vValue      As Variant
Dim eProperty   As peOBJ_MAPSRC_PJNPROPS
Dim eCode       As peOBJ_MAPSRC_PJNTYPES

    If coProjTrvw Is Nothing Then
        Set coProjTrvw = New gpcTreeView
        Set coProjTrvw.TreeControl = Me.FrameC_ProjTrv
        coProjTrvw.CheckBoxes(bTriState:=False) = True
    Else
        coProjTrvw.NodesClear
    End If

    Set cValues = ThisWorkbook.Maps.MapsSourcesSearch.ReachableValues( _
                        peFCT_MSINDX_ATTRIBT_PROJECTION, SelectorScopeFilter())

    Set dctChecked = New gpcDictionary
    For Each vValue In ThisWorkbook.Maps.MapsSourcesSearch.GetAttributeFilter(cdctFilter, peFCT_MSINDX_ATTRIBT_PROJECTION)
        dctChecked(CStr(vValue)) = vbNullString
    Next

    For eProperty = peOBJ_MAPSRC_PJNPROP_CONFORMAL To peOBJ_MAPSRC_PJNPROP_OTHER
        Set oGroup = Nothing
        For Each vValue In cValues
            eCode = CLng(vValue)
            If ThisWorkbook.Maps.MapsProjections.GetConservedProperty(eCode) = eProperty Then
                If oGroup Is Nothing Then
                '-- "PROP" prefix : a group key must never collide with a leaf key, which is a code
                    Set oGroup = coProjTrvw.AddRoot("PROP" & CStr(eProperty), _
                                    ThisWorkbook.Maps.MapsProjections.GetPropertyLabel(eProperty))
                    oGroup.Expanded = True
                End If
                Set oLeaf = oGroup.AddChild(CStr(vValue), _
                                ThisWorkbook.Maps.MapsProjections.GetLabel(eCode))
                If dctChecked.Exists(CStr(vValue)) Then oLeaf.Checked = peFCT_TRNODE_CHCKMDE_CHECKED
            End If
        Next
    Next

    coProjTrvw.Refresh

    ThisWorkbook.Maps.MapsSourcesSearch.SetAttributeFilter _
            cdctFilter, peFCT_MSINDX_ATTRIBT_PROJECTION, ReadCheckedLeaves(coProjTrvw)

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, Me.Name & ".PopulateProjectionTree", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : (Re)builds the library selector from what is still reachable
'-- Prerequisites : cdctFilter set
'-- Invoked       : Me>coCdSpTrvw_NodeCheckChanged, >coProjTrvw_NodeCheckChanged,
'                   >coSrceTrvw_NodeCheckChanged, >PopulateAllSelectorTrees
'-- Args          : none
'-- N.B           : Flat - libraries have no hierarchy, so each one is a childless root. The tree
'                   is used for its checkboxes, not for its levels : it renders a plain column of
'                   boxes, and it costs less to lay out than a set of dynamic MSForms checkboxes
'-- N.B           : always shown, even with one library : the user sees where the maps come from
'----------------------------------------------------------
Private Sub PopulateLibraryTree()

    On Error GoTo ErrH:

Dim cValues     As Collection
Dim dctChecked  As gpcDictionary
Dim oLeaf       As gpcTreeNode
Dim vValue      As Variant

    If coLibrTrvw Is Nothing Then
        Set coLibrTrvw = New gpcTreeView
        Set coLibrTrvw.TreeControl = Me.FrameC_LibrTrv
        coLibrTrvw.CheckBoxes(bTriState:=False) = True
    Else
        coLibrTrvw.NodesClear
    End If

    Set cValues = ThisWorkbook.Maps.MapsSourcesSearch.ReachableValues( _
                        peFCT_MSINDX_ATTRIBT_LIBRARY, SelectorScopeFilter())

    Set dctChecked = New gpcDictionary
    For Each vValue In ThisWorkbook.Maps.MapsSourcesSearch.GetAttributeFilter(cdctFilter, peFCT_MSINDX_ATTRIBT_LIBRARY)
        dctChecked(CStr(vValue)) = vbNullString
    Next

    For Each vValue In cValues
        Set oLeaf = coLibrTrvw.AddRoot(CStr(vValue), CStr(vValue))
        If dctChecked.Exists(CStr(vValue)) Then oLeaf.Checked = peFCT_TRNODE_CHCKMDE_CHECKED
    Next

    coLibrTrvw.Refresh

    ThisWorkbook.Maps.MapsSourcesSearch.SetAttributeFilter _
            cdctFilter, peFCT_MSINDX_ATTRIBT_LIBRARY, ReadCheckedLeaves(coLibrTrvw)

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, Me.Name & ".PopulateLibraryTree", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : (Re)builds the source selector from what is still reachable
'-- Prerequisites : cdctFilter set
'-- Invoked       : Me>coCdSpTrvw_NodeCheckChanged, >coLibrTrvw_NodeCheckChanged,
'                   >coProjTrvw_NodeCheckChanged, >PopulateAllSelectorTrees
'-- Args          : none
'-- N.B           : Flat, like the libraries : providers have no hierarchy, so each one is a
'                   childless root and the tree is used for its checkboxes alone
'-- N.B           : hidden below two distinct values. Its constraint goes with it : one that the user cannot
'                   see or undo would silently narrow every later query
'----------------------------------------------------------
Private Sub PopulateSourceTree()

    On Error GoTo ErrH:

Dim cValues     As Collection
Dim dctChecked  As gpcDictionary
Dim oLeaf       As gpcTreeNode
Dim vValue      As Variant
Dim bShow       As Boolean

    bShow = (ThisWorkbook.Maps.MapsSourcesSearch.ReachableValues(peFCT_MSINDX_ATTRIBT_SOURCE).Count > 1)
    Me.FrameC_SrceTrv.Visible = bShow
    Me.LabelC_SrceTre.Visible = bShow

    If Not bShow Then
        ThisWorkbook.Maps.MapsSourcesSearch.SetAttributeFilter cdctFilter, peFCT_MSINDX_ATTRIBT_SOURCE, Nothing
        Exit Sub
    End If

    If coSrceTrvw Is Nothing Then
        Set coSrceTrvw = New gpcTreeView
        Set coSrceTrvw.TreeControl = Me.FrameC_SrceTrv
        coSrceTrvw.CheckBoxes(bTriState:=False) = True
    Else
        coSrceTrvw.NodesClear
    End If

    Set cValues = ThisWorkbook.Maps.MapsSourcesSearch.ReachableValues( _
                        peFCT_MSINDX_ATTRIBT_SOURCE, SelectorScopeFilter())

    Set dctChecked = New gpcDictionary
    For Each vValue In ThisWorkbook.Maps.MapsSourcesSearch.GetAttributeFilter(cdctFilter, peFCT_MSINDX_ATTRIBT_SOURCE)
        dctChecked(CStr(vValue)) = vbNullString
    Next

    For Each vValue In cValues
        Set oLeaf = coSrceTrvw.AddRoot(CStr(vValue), CStr(vValue))
        If dctChecked.Exists(CStr(vValue)) Then oLeaf.Checked = peFCT_TRNODE_CHCKMDE_CHECKED
    Next

    coSrceTrvw.Refresh

    ThisWorkbook.Maps.MapsSourcesSearch.SetAttributeFilter _
        cdctFilter, peFCT_MSINDX_ATTRIBT_SOURCE, ReadCheckedLeaves(coSrceTrvw)

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, Me.Name & ".PopulateSourceTree", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Rebuilds the three selector trees
'-- Prerequisites : cdctFilter set
'-- Invoked       : Me>CmdBtn_ClrFltr_Click, >coTxonmyTrvw_NodeSelected, >UserForm_Activate
'-- Args          : none
'-- N.B           : for the callers that are outside any selector's own event. A check handler
'                   never calls this one : it rebuilds the two other trees by name, because
'                   rebuilding the tree whose click is still on the stack would tear down that
'                   very node UI
'----------------------------------------------------------
Private Sub PopulateAllSelectorTrees()

    On Error GoTo ErrH:

    PopulateCodeSpaceTree
    PopulateProjectionTree
    PopulateLibraryTree
    PopulateSourceTree

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, Me.Name & ".PopulateAllSelectorTrees", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : The checked leaves of a selector tree, as filter values
'-- Prerequisites : a tree of at most two levels
'-- Invoked       : Me>coLibrTrvw_NodeCheckChanged, >coProjTrvw_NodeCheckChanged,
'                   >coSrceTrvw_NodeCheckChanged, >PopulateLibraryTree, >PopulateProjectionTree,
'                   >PopulateSourceTree
'-- Args          : oTree - the selector tree
'-- Returns       : a Collection of leaf keys
'-- N.B           : Leaves only, a leaf being a node with no children whatever its depth : the
'                   library selector is flat, its values sitting at root level. The index matches
'                   values and knows nothing of the grouping : an authority - or a conserved
'                   property - is a convenience that cascades onto its children, and only the
'                   children carry an index value
'----------------------------------------------------------
Private Function ReadCheckedLeaves(ByRef oTree As gpcTreeView) As Collection

    On Error GoTo ErrH:

Dim oRoot  As gpcTreeNode
Dim oChild As gpcTreeNode

    Set ReadCheckedLeaves = New Collection
    If oTree Is Nothing Then Exit Function

    For Each oRoot In oTree.RootNodes
        If oRoot.ChildNodes Is Nothing Then
            If oRoot.Checked = peFCT_TRNODE_CHCKMDE_CHECKED Then ReadCheckedLeaves.Add oRoot.Key
        Else
            For Each oChild In oRoot.ChildNodes
                If oChild.Checked = peFCT_TRNODE_CHCKMDE_CHECKED Then ReadCheckedLeaves.Add oChild.Key
            Next
        End If
    Next

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, Me.Name & ".ReadCheckedLeaves", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Rebuilds the maps tree from the current filter : the sources, in bold, and under
'                   each one its couples (sources groups) ; keeps the selected node when the new tree
'                   still holds it
'-- Prerequisites : cdctFilter set
'-- Invoked       : Me>CmdBtn_ClrFltr_Click, >coCdSpTrvw_NodeCheckChanged,
'                   >coLibrTrvw_NodeCheckChanged, >coProjTrvw_NodeCheckChanged,
'                   >coSrceTrvw_NodeCheckChanged, >coTxonmyTrvw_NodeSelected
'-- Args          : none
'-- N.B           : a couple answers for its group's node, not its source's (mxMaps>GetAvailableMapSourceGroups) :
'                   under Africa, the world map's Africa couple arrives without the world map. That source
'                   is then shown as a header (csMAPS_KEY_HEADER), which holds the couple and cannot be chosen
'-- N.B           : couples only when ListsCouples says so - the rule the taxonomy counts read too
'-- N.B           : the node is found again by its KEY, and reselected under cbRestoringSelection so that
'                   the selection it raises does not rebuild the scratch map and the panels that already
'                   describe it
'----------------------------------------------------------
Private Sub RefreshSourcesList()

    On Error GoTo ErrH:

Dim avSources()
Dim avSourcesGroups()
Dim cNode               As Collection
Dim dctHolders          As gpcDictionary    'source key -> the node its couples hang under
Dim oHolder             As gpcTreeNode
Dim oNode               As gpcTreeNode
Dim sNodeID             As String
Dim sSelectedKey        As String
Dim sSourceKey          As String
Dim sSourceLabel        As String
Dim sCoupleKey          As String
Dim sCaption            As String
Dim sPrefix             As String
Dim sSeparator          As String
Dim bKept               As Boolean
Dim i                   As Long

'---- the selected node, by its key, before the rebuild drops it
    sSelectedKey = SelectedMapKey()

'---- the selected taxonomy node lives in the filter like every other attribute : no second piece of state
    Set cNode = ThisWorkbook.Maps.MapsSourcesSearch.GetAttributeFilter(cdctFilter, peFCT_MSINDX_ATTRIBT_DISPLAYNODE)
    If cNode.Count = 1 Then sNodeID = CStr(cNode(1))

    avSources = ThisWorkbook.Maps.GetAvailableMapSources(cbOnlyAvailable, cdctFilter)

    If coMapsTrvw Is Nothing Then
        Set coMapsTrvw = New gpcTreeView
        Set coMapsTrvw.TreeControl = Me.FrameC_MapsLst
        coMapsTrvw.CheckBoxes(bTriState:=False) = False
    Else
        coMapsTrvw.NodesClear
    End If

'---- the sources, in bold : the maps one chooses as they are
    Set dctHolders = New gpcDictionary
    If Len(CStr(avSources(LBound(avSources, 1), 0))) > 0 Then
        For i = LBound(avSources, 1) To UBound(avSources, 1)
            sSourceKey = CStr(avSources(i, peCTL_CLSTBX_COLINDX_ALLUFS_DFLTKEYCOL))
            Set oNode = coMapsTrvw.AddRoot(sSourceKey, CStr(avSources(i, 0)))
            oNode.Bold = True
            dctHolders.Add sSourceKey, oNode
        Next i
    End If

'---- each couple under its source, captioned by its group alone : the source already names the map
    If ListsCouples() Then
        avSourcesGroups = ThisWorkbook.Maps.GetAvailableMapSourceGroups(sNodeID, cbOnlyAvailable, cdctFilter)
        If Len(CStr(avSourcesGroups(LBound(avSourcesGroups, 1), 0))) > 0 Then
            sSeparator = GetText("UFM_UFMINFOS_CTL_VLUE_COUPLESEPARATOR")
            For i = LBound(avSourcesGroups, 1) To UBound(avSourcesGroups, 1)
                sCoupleKey = CStr(avSourcesGroups(i, peCTL_CLSTBX_COLINDX_ALLUFS_DFLTKEYCOL))
                sSourceKey = ThisWorkbook.Maps.MapsTaxonomyCoverage.SourcesGroupValue( _
                                sCoupleKey, peFCT_MSINDX_GSRCATT_SOURCEKEY)
                sSourceLabel = ThisWorkbook.Maps.MapsSourcesSearch.ValueOf(sSourceKey, peFCT_MSINDX_ATTRIBT_LABEL)
            '-- the source's own node, or a header when this taxonomy node does not list it
                If dctHolders.Exists(sSourceKey) Then
                    Set oHolder = dctHolders.Item(sSourceKey)
                Else
                    Set oHolder = coMapsTrvw.AddRoot(csMAPS_KEY_HEADER & sSourceKey, sSourceLabel)
                    dctHolders.Add sSourceKey, oHolder
                End If
            '-- the couple's label is "<source> - <group>" (mxMapsTaxonomyCoverage>BuildSourcesGroups) :
            '   under its source, the group is enough
                sCaption = CStr(avSourcesGroups(i, 0))
                sPrefix = sSourceLabel & sSeparator
                If Len(sSourceLabel) > 0 And Left$(sCaption, Len(sPrefix)) = sPrefix Then _
                    sCaption = Mid$(sCaption, Len(sPrefix) + 1)
                oHolder.AddChild sCoupleKey, sCaption
            Next i
        End If
    End If

'---- one sort over sources and headers alike : the user reads the tree by label, never by which of the
'     two producers minted a node
    coMapsTrvw.SortAll
    coMapsTrvw.Refresh

'---- the selection survives the rebuild when its node does, and the panels with it ; otherwise the panels
'     are emptied
    If Len(sSelectedKey) > 0 Then
        cbRestoringSelection = True
        bKept = coMapsTrvw.RevealByKey(sSelectedKey)
        cbRestoringSelection = False
    End If
    If Not bKept Then ClearSourceSelection

    Exit Sub

ErrH:
    Dim lErrN As Long, sErrSrc As String, sErrDesc As String, lErrLine As Long
    lErrN = Err.Number: sErrSrc = Err.Source: sErrDesc = Err.Description: lErrLine = Erl
    '-- a flag left raised would make every later click in the tree a no-op
    cbRestoringSelection = False
    fmodErrors_RaiseError lErrN, sErrSrc, Me.Name & ".RefreshSourcesList", sErrDesc, lErrLine

End Sub

'----------------------------------------------------------
'-- Purpose       : The key of the map selected in the maps tree : a source or a couple
'-- Prerequisites : none
'-- Invoked       : Me>CmdBtn_ChsnMap_Click, >RefreshSourcesList
'-- Args          : none
'-- Returns       : the composite key ; "" when nothing is selected, or a header
'----------------------------------------------------------
Private Function SelectedMapKey() As String

    On Error GoTo ErrH:

Dim oNode As gpcTreeNode

    If coMapsTrvw Is Nothing Then Exit Function
    Set oNode = coMapsTrvw.SelectedNode
    If oNode Is Nothing Then Exit Function
    If Left$(oNode.Key, Len(csMAPS_KEY_HEADER)) = csMAPS_KEY_HEADER Then Exit Function

    SelectedMapKey = oNode.Key

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, Me.Name & ".SelectedMapKey", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Whether the panel offers couples (sources groups) : only when a map is to be drawn
'-- Prerequisites : none
'-- Invoked       : Me>PopulateTaxonomyTree, >RefreshSourcesList, >RefreshTaxonomyCounts
'-- Args          : none
'-- Returns       : True for ADDMAP
'-- N.B           : one rule for the list and the counts : modifying or (de)activating acts on a source,
'                   and a couple would only hand it that source under another name. Both read it here,
'                   so the tree never announces what the list does not show
'----------------------------------------------------------
Private Function ListsCouples() As Boolean
    
    On Error GoTo ErrH:
    
    ListsCouples = (ThisWorkbook.Maps.MapSourcePendingAction = peFCT_MAPSHT_ACTTYPE_ADDMAP)
    
    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, Me.Name & ".ListsCouples", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Empties what describes the selected source, once none is selected : the settings, the
'                   sectors tree, the scratch map and the pre-armed slots
'-- Prerequisites : none
'-- Invoked       : Me>coMapsTrvw_NodeSelected, >RefreshSourcesList, >coTxonmyTrvw_NodeSelected
'-- Args          : none
'-- N.B           : the scratch map is released through the owned member : ResetNewMapVariables nulls
'                   SourceSheetForNewMap.Parent, so that pointer cannot be relied on to reach it
'-- N.B           : the pre-armed slots are emptied as a click on a plain source empties them : a
'                   sources group armed by the last click must not outlive its row
'----------------------------------------------------------
Private Sub ClearSourceSelection()

    On Error GoTo ErrH:

'---- Settings and sectors tree
    Me.CLstBx_MapStgs.Clear
    ReleaseTree coTrvw
    Set coTrvw = Nothing
    
'---- Scratch map of the last click
    If Not cmxScratchMap Is Nothing Then
        cmxScratchMap.ReleaseMap
        Set cmxScratchMap = Nothing
    End If
    If Not cmxMpSrcSht Is Nothing Then
        Set cmxMpSrcSht.Parent = Nothing
        Set cmxMpSrcSht.ParentMap = Nothing
    End If

'---- Pre-armed slots
    With ThisWorkbook.Maps
        .PreArmedGroupsListCodeName = vbNullString
        .PreArmedGroupID = vbNullString
    End With

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, Me.Name & ".ClearSourceSelection", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Recomputes the taxonomy counts and rewrites the node captions in place
'-- Prerequisites : the taxonomy tree is built
'-- Invoked       : Me>CmdBtn_ClrFltr_Click, >coCdSpTrvw_NodeCheckChanged,
'                   >coLibrTrvw_NodeCheckChanged, >coProjTrvw_NodeCheckChanged,
'                   >coSrceTrvw_NodeCheckChanged
'-- Args          : none
'-- N.B           : in place, not a rebuild : PopulateTaxonomyTree would throw away the user's
'                   expansion and selection on every tick of a selector. Caption is the one node
'                   property whose setter does not repaint, hence the explicit Refresh
'-- N.B           : the counts must follow the filter, or the tree announces maps the list does
'                   not show - which is the tree lying
'----------------------------------------------------------
Private Sub RefreshTaxonomyCounts()

    On Error GoTo ErrH:

Dim oMpTxonmySht As mxMapsTaxonomySheet
Dim oNode        As gpcTreeNode

    If coTxonmyTrvw Is Nothing Then Exit Sub

    Set oMpTxonmySht = ThisWorkbook.Maps.MapsTaxonomySheet
    oMpTxonmySht.GetNodeCounts cdctOwnCounts, cdctCumulCounts, cbOnlyAvailable, cdctFilter, ListsCouples()

    For Each oNode In coTxonmyTrvw.Nodes
        oNode.Caption = TaxonomyNodeCaption(oMpTxonmySht, oNode.Key, oNode.Expanded)
        oNode.Bold = (cdctCumulCounts(oNode.Key) > 0)
    Next

    coTxonmyTrvw.Refresh

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, Me.Name & ".RefreshTaxonomyCounts", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : The filter the selectors reason on : the panel's filter, with the display-node
'                   attribute widened to every node covering the selected ones
'-- Prerequisites : cdctFilter set
'-- Invoked       : Me>PopulateCodeSpaceTree, >PopulateLibraryTree, >PopulateProjectionTree,
'                   >PopulateSourceTree
'-- Args          : none
'-- Returns       : a copy - the panel's own filter is never touched
'-- N.B           : a terminal node such as Africa carries no source of its own (the world map sits on the
'                   root), it carries sources groups. The selectors are therefore filtered on the sources
'                   that can serve this node, directly or through one of their groups : they show what the
'                   list shows
'-- N.B           : the list and the tree counts keep the narrow filter on purpose : widening there
'                   would show the world map under Africa, which is not what that node promises
'-- N.B           : this form only decides which filter the selectors get : the coverage of a node
'                   belongs to mxMapsTaxonomyCoverage, the shape of a filter to mxMapsSourcesSearch
'----------------------------------------------------------
Private Function SelectorScopeFilter() As gpcDictionary

    On Error GoTo ErrH:

Dim dctOut  As gpcDictionary
Dim cNodes  As Collection

    With ThisWorkbook.Maps

        Set dctOut = .MapsSourcesSearch.CopyFilter(cdctFilter)

    '-- no node selected : there is nothing to widen
        Set cNodes = .MapsSourcesSearch.GetAttributeFilter(cdctFilter, peFCT_MSINDX_ATTRIBT_DISPLAYNODE)
        If cNodes.Count > 0 Then _
            .MapsSourcesSearch.SetAttributeFilter dctOut, peFCT_MSINDX_ATTRIBT_DISPLAYNODE, _
                                                  .MapsTaxonomyCoverage.DisplayNodesCovering(cNodes)

    End With

    Set SelectorScopeFilter = dctOut

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, Me.Name & ".SelectorScopeFilter", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Wrapper for ThisWorkbook.Maps.MapsLocalizer.GetText.
'-- Prerequisites : None
'-- Invoked       : Me>AddCodeSpaceTerritoryNode, >CmdBtn_ChsnMap_Click, >coMapsTrvw_NodeSelected,
'                   >PopulateCodeSpaceTree, >RefreshSourceInfosAndTreeView, >RefreshSourcesList, >UserForm_Activate
'-- Args          : sText - the string ID
'-- Returns       : the localized text
'----------------------------------------------------------
Private Function GetText(ByVal sText As String) As String
    
    GetText = ThisWorkbook.Maps.MapsLocalizer.GetText(sText)
    
End Function


