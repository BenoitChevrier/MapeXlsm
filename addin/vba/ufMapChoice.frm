VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} ufMapChoice 
   Caption         =   "Dessin du fond de carte"
   ClientHeight    =   10030
   ClientLeft      =   90
   ClientTop       =   420
   ClientWidth     =   12460
   OleObjectBlob   =   "ufMapChoice.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "ufMapChoice"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False






'******************************************************************************
' MapeXlsm project - (c) B. Chevrier
' SPDX-License-Identifier: LicenseRef-MapeXlsm-1.0
' Licensed under the MapeXlsm License 1.0
' https://mapexlsm.fr/licence
' Third-party notices : see the NOTICE file
'******************************************************************************

'------------------------------------------------------------------------------
'
' Class name    : ufMapChoice
' Purpose       : allows to choose which map should be drawn and draws it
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
' Private UserForm_Initialize         ()                                                : uf initialization : gets the source sheet for the new map
' Private UserForm_Activate           ()                                                : uf activation : localizes the form, fills the map and groups-list comboboxes
' Private UserForm_QueryClose         (Cancel As Integer, CloseMode As Integer)         : uf closing : validates the selection, stores the selected IDs, deletes the tree
' Private UserForm_Terminate          ()                                                : uf termination (no-op)
'--------------------------------------

'--------------------------------------
' Events (Controls)
'--------------------------------------
' Private CmbBox_MapChce_Change()                                                       : map chosen : creates the map, loads its source settings and (static groups) the tree
' Private CmbBox_LGpSltn_Change()                                                       : groups-list chosen : fills the group combobox, or shows the tree if 'No group'
' Private CmbBox_GrpSltn_Change()                                                       : group chosen : shows the tree for that group's sectors
' Private ChkBox_AllScts_Click()                                                        : 'all sectors' toggled : (un)checks every tree node
' Private CmbBox_ByGroup_Change()                                                       : select-by-group : checks the tree nodes of the chosen group
' Private CmbBox_ByLevel_Change()                                                       : select-by-level : checks the tree nodes down to the chosen level
' Private coTrvw_NodeCheckChanged (ByVal oNode As gpcTreeNode)                          : a checkbox changed in the tree
' Private CmdBtn_DrawMap_Click()                                                        : 'draw map' button : closes the form (proceeds to drawing)
' Private ChkBox_NghbVis_Change ()                                                      : the auto-proposal switch
'--------------------------------------

'--------------------------------------
' Methods
'--------------------------------------
' Private DisplayTree                 () As Boolean                                     : builds and displays the sectors tree (gpcTreeView)
' Private ReleaseTree                 (ByVal oTree As gpcTreeView)                      : clears a tree and unhooks its frame, before it is replaced or dropped
' Private SelectionFrameVisibility    (ByVal bShowFrame As Boolean)                     : shows / hides the selection frame and (re)fills its comboboxes
' Private SelectAll                   (ByVal oNode As gpcTreeNode, _
'                                      ByVal bValue As Boolean, _
'                                      ByVal iLvl As Integer, _
'                                      Optional ByVal sGroupID)                         : recursively (un)checks tree nodes by level and optional group
' Private GetSelectedIDsArray         (ByRef oParentNode As gpcTreeNode)                : collects the checked sectors' GroupedID / Level pairs
' Private IsGroupNodeKey              (ByVal sKey As String) As Boolean                 : True when a tree node key designates a group (level-0) node
' Private RecomputeNeighboursSiblings (ByRef oParentNode As gpcTreeNode)                : applies the neighbour proposal to one sibling set
' Private SyncSourceLandsAvailability ()                                                : offers the lands outside the perimeter on a selection covering the whole source
' Private IsSourceExtentCovered       (ByVal oNode As gpcTreeNode) As Boolean           : whether a node's whole area is drawn (selection or neighbour)
' Private RecomputeNeighboursBranch   (ByRef oParentNode As gpcTreeNode, _
'                                      ByVal bClear As Boolean)                         : recomputes the neighbour proposal over a whole branch (box re-ticked), or clears every greyed
' Private PreArmGroupsFromCatalogue   ()                                                : opens the wizard on the groups list and group a catalogue sources group names
' Private FillGroupsCombo             (ByVal sGrpsListCode As String, _
'                                      [ByVal bWholeDivisionFirst As Boolean = False])  : fills the group combo from a groups list, optionally headed by the 'whole division' item
' Private GetText                     (ByVal sStringID As String, _
'                                      Optional ByVal sLang As String = "") As String   : wrapper for Maps>GetText i18n function (optional language)
' Private FillGroupsListsCombo        ()                                                : (Re)fills the groups-lists combo, keeping only the lists whose code space matches the map's
'--------------------------------------

Option Explicit
Option Base 1

'----- Class variables
Private WithEvents coTrvw               As gpcTreeView
Attribute coTrvw.VB_VarHelpID = -1

Private cmxMpSrcSht                     As mxMapSourceSheet

Private cavSectorsGroups()
Private cavSelectedGroupedIDs()
Private csMapLabel                      As String
Private cbAreGroupsStatic               As Boolean
Private cbAreGroupsDefined              As Boolean
'-- the chosen source carries lands outside its perimeter : ChkBox_BkgLand may be offered, when the
'   selection covers the whole source (SyncSourceLandsAvailability)
Private cbSourceHasLand                 As Boolean
Private cbIsLoadedTreeview              As Boolean
Private cbCBoxChangedFromCode           As Boolean
Private clNodesCount                    As Long

Private cavNeighbourIDs()
Private clNeighbourCount                As Long

'-- Class constants
Private Const ciGRP_ID                  As Integer = 1
Private Const ciGRP_SHORTLABEL          As Integer = 2
Private Const ciGRP_LONGLABEL           As Integer = 3
Private Const csDEFAULTGROUPID          As String = "___"
Private Const csMAPROOT                 As String = "Root"
'-- combo key of the "Source groups" entry : the map draws with the source's own static
'   groups. Distinct from any Grps_* sheet codename and from csDEFAULTGROUPID
Private Const csSOURCEGROUPSKEY         As String = "__SRCGRPS__"

Private Const ciTREE_EXPANDED_MAX       As Long = 100

'----------------------------------------------------------
' Properties
'----------------------------------------------------------

Public Property Get UfI18nID() As peI18N_CONTAINER_NAMES
    UfI18nID = peI18N_CONTAINER_NAME_UFMAPCHOICE
End Property


'----------------------------------------------------------
' Events (UserForm)
'----------------------------------------------------------

Private Sub UserForm_Initialize()

    On Error GoTo ErrH:
    
    Set cmxMpSrcSht = ThisWorkbook.Maps.SourceSheetForNewMap
    
    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, Me.Name & ".UserForm_Initialize", Err.Description, Erl

End Sub

Private Sub UserForm_Activate()

    On Error GoTo ErrH:
    
Dim i As Long
Dim sPreselectedKey As String
    
    ThisWorkbook.Maps.MapsLocalizer.LocalizeForm Me
    
'---- Groups-lists combo first : selecting a map fires CmbBox_MapChce_Change, which reads
'     CmbBox_LGpSltn.List(0)
    FillGroupsListsCombo

'---- the map source key is built from the sheet ufMapsInfos already resolved : the wizard inherits that
'     choice, it does not re-derive it. Two copies of one library share a UID, so re-deriving
'     would silently answer the other copy
    sPreselectedKey = ThisWorkbook.Maps.MapsLibraries.MakeMapSourceKey(cmxMpSrcSht.SourceSheet)

    With CmbBox_MapChce
    .List = ThisWorkbook.Maps.GetAvailableMapSources

    If Len(sPreselectedKey) > 0 Then
        '-- setting ListIndex fires Change, which would reset the identity tat was just inherited
        '   Flag prevents those events
        cbCBoxChangedFromCode = True
        For i = 0 To .ListCount - 1
            If .List(i, peCTL_CLSTBX_COLINDX_ALLUFS_DFLTKEYCOL) = sPreselectedKey Then
                .ListIndex = i
                Exit For
            End If
        Next i
        cbCBoxChangedFromCode = False
    End If
    End With

'---- Resets new map variables
    cmxMpSrcSht.ResetNewMapVariables 'Resets ThisWorkBook.Maps.SourceSheetForNewMap

'---- Fills languages combobox
    FillLanguagesCombo
    
'---- ... and only then the catalogue's hand-off : the reset clears the three properties the
'     pre-arming targets, so arming before it would arm nothing
    PreArmGroupsFromCatalogue

    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, Me.Name & ".UserForm_Activate", Err.Description, Erl

End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)

    On Error GoTo ErrH:
    
    Select Case True
        
'---- Case userform is closed not using command button
    Case CloseMode <> 1
        
        If MsgBox(GetText("UFM_UFMCHOIC_MSG_TEXT_DELETEMAP"), vbOKCancel + vbQuestion) = vbOK Then
            ThisWorkbook.Maps.MapDrawingCanceled = True
            ThisWorkbook.Maps.SourceSheetForNewMap.ResetNewMapVariables
        Else
            Cancel = 1
        End If
 
'---- Case userform is closed using button 'DrawMap'
    
    Case CloseMode = 1
        
    '-- Exits if treeview was not implemented
        If coTrvw Is Nothing Then
            MsgBox GetText("UFM_UFMCHOIC_MSG_TEXT_NODRAWINGWITHOUTSELECTION"), vbExclamation
            Cancel = 1
            Exit Sub
        Else
    '-- ... else populates cavSelectedGroupedIDs which is an array of GroupedID/Level pairs for each selected sector
            GetSelectedIDsArray coTrvw.RootNodes(1)
            'Exits is no sectors was selected in treeview
            If clNodesCount = 0 Then
                MsgBox GetText("UFM_UFMCHOIC_MSG_TEXT_NODRAWINGWITHOUTSELECTION"), vbExclamation
                Cancel = 1
                Exit Sub
            Else
            '... else loads SelectedGroupedIDs array in mxMapSourceSheet and jumps back in Map>DrawMap
            '    SelectedGroupIDs array is used in mxMap>DrawMap
                cmxMpSrcSht.SelectedGroupedIDs = cavSelectedGroupedIDs
                '-- draw-time background choice, carried by the map being drawn : water
                '   provenance (source / auto / none) combined with the frame checkbox ;
                '   the source's inland waters travel as their own independent flag
                With ThisWorkbook.Maps.ActiveMap
                    '-- the map's language, chosen in the wizard : DrawMap builds the label table
                    '   in it, and the tree the user has just read was already in it
                    If CmbBox_LangSlt.ListIndex >= 0 Then _
                        .Language = CStr(CmbBox_LangSlt.List( _
                            CmbBox_LangSlt.ListIndex, peCTL_CLSTBX_COLINDX_ALLUFS_DFLTKEYCOL))

                    If Me.COptBt_OcnSrce.Value Then
                        .BackgroundChoice = IIf(Me.ChkBox_BkgFrme.Value, _
                            peOBJ_MTYPES_BGSMODE_SRCOCEANFRAME, peOBJ_MTYPES_BGSMODE_SRCOCEAN)
                    ElseIf Me.COptBt_OcnAuto.Value Then
                        .BackgroundChoice = IIf(Me.ChkBox_BkgFrme.Value, _
                            peOBJ_MTYPES_BGSMODE_OCEANFRAME, peOBJ_MTYPES_BGSMODE_OCEAN)
                    Else
                        .BackgroundChoice = IIf(Me.ChkBox_BkgFrme.Value, _
                            peOBJ_MTYPES_BGSMODE_FRAME, peOBJ_MTYPES_BGSMODE_NONE)
                    End If
                    .AreInlandWatersDrawn = Me.ChkBox_BkgRvrs.Value
                    '-- a greyed box keeps the user's tick for later, but is not applied
                    .AreSourceLandsDrawn = Me.ChkBox_BkgLand.Value And Me.ChkBox_BkgLand.Enabled
                End With
                '-- neighbours travel like the selection does : the greyed nodes are
                '   the visible truth, auto-proposed or hand-adjusted
                If clNeighbourCount > 0 Then cmxMpSrcSht.SelectedNeighbourIDs = cavNeighbourIDs
            End If
        End If
           
    End Select

'---- Deletes TreeView
    If Not coTrvw Is Nothing Then
        coTrvw.TerminateTree
        Set coTrvw = Nothing
    End If
           
    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, Me.Name & ".UserForm_QueryClose", Err.Description, Erl
    
End Sub

Private Sub UserForm_Terminate()

    On Error GoTo ErrH:

    'Nothing
    
    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, Me.Name & ".UserForm_Terminate", Err.Description, Erl

End Sub


'----------------------------------------------------------
' Events (Controls)
'----------------------------------------------------------

Private Sub CmbBox_MapChce_Change()

    On Error GoTo ErrH:
    
    If CmbBox_MapChce.ListIndex <> -1 Then
     
    '-- Reinitializes TreeView if new map choice after a first map choice and a first group choice
        ReleaseTree coTrvw
        Set coTrvw = Nothing
        cbIsLoadedTreeview = False
    
        With ThisWorkbook.Maps
    
    '-- Creates a new mxMap object while settings ActiveMap properties
        'N.B. : At that stage new mxMap has only two defined properties : Parent and SheetCodeName
        If Not .ActiveMap Is Nothing Then Set .ActiveMap = Nothing 'in case the new map is created from an existing map
        '-- Identity resolution : an homonym map from another workbook must not be picked up as the embryo of this creation
        Dim mxEmbryoMap As mxMap
        Set mxEmbryoMap = .MapForSheet(ActiveSheet)
        If mxEmbryoMap Is Nothing Then
            Set .ActiveMap = .AddMap(ActiveSheet.CodeName)
        Else
            Set .ActiveMap = mxEmbryoMap
        End If
    
    '-- Gets choosed map source settings
        '- Initializes cmxMpSrcSht which is a ThisWorkBook.Maps.SourceSheetForNewMap object containing new map source infos
        .SourceSheetForNewMap.ResetNewMapVariables 'Resets ThisWorkBook.Maps.SourceSheetForNewMap
        Set cmxMpSrcSht = .SourceSheetForNewMap

        End With

        '- Initializes source map core settings, including IDs lengths
        With cmxMpSrcSht
            '-- from-code preselection : the identity comes from ufMapsInfos and is inherited
            '   as is. Everything below still runs - settings, groups, treeview, combos - only
            '   the resolution is skipped : re-deriving it from the list key would be harmless
            '   on a unique library, but two copies share a UID and it could answer the other
            If Not cbCBoxChangedFromCode Then
                Dim sSelectedKey As String, sSelectedUID As String, sSelectedFolder As String
                Dim sSelectedFile As String, sSelectedSourceSheetCodeName As String
                Dim oSelectedSheet As Worksheet
                sSelectedKey = _
                  CmbBox_MapChce.List(CmbBox_MapChce.ListIndex, peCTL_CLSTBX_COLINDX_ALLUFS_DFLTKEYCOL)
                ThisWorkbook.Maps.MapsLibraries.GetMapSourceKeyComponents sSelectedKey, _
                    sSelectedUID, sSelectedFolder, sSelectedFile, sSelectedSourceSheetCodeName
                '-- the exact file : the UID alone cannot tell two copies of a library apart
                Set oSelectedSheet = ThisWorkbook.Maps.MapsLibraries.SheetByFullKey( _
                    sSelectedUID, sSelectedFolder, sSelectedFile, sSelectedSourceSheetCodeName)
                If Not oSelectedSheet Is Nothing Then .SetSourceSheetIdentity oSelectedSheet
            End If
            csMapLabel = .GetSettingsMapLabel
            cbAreGroupsStatic = .GetSettingsGroupsAreStatic
            .AreGroupsStatic = cbAreGroupsStatic
        '-- Background policy -> UI. Two provenance columns, the source's own background and the synthetic
        '   one, plus an independent frame checkbox. The source column has three families, enabled by what the
        '   source carries : water provenance (radio), inland waters and neighbouring lands (two checkboxes) ;
        '   a source may carry lands and no ocean
        '-- The synthetic column and the frame are always available. The lands outside the perimeter are
        '   offered only when the selection covers the whole source (SyncSourceLandsAvailability) : around a
        '   partial drawing they would frame a gap
            Dim bSrcOcean As Boolean, bSrcInland As Boolean, bSrcLand As Boolean
            bSrcOcean = .HasSourceBackgroundType(peOBJ_MTYPES_BGSTYPE_OCEAN)
            bSrcInland = .HasSourceBackgroundType(peOBJ_MTYPES_BGSTYPE_LAKE) _
                      Or .HasSourceBackgroundType(peOBJ_MTYPES_BGSTYPE_RIVER)
            bSrcLand = .HasSourceBackgroundType(peOBJ_MTYPES_BGSTYPE_LAND)
            Me.FrameC_BkgSrce.Enabled = bSrcOcean Or bSrcInland Or bSrcLand
            Me.COptBt_OcnSrce.Enabled = bSrcOcean
            Me.COptBt_BgSNone.Enabled = bSrcOcean
            Me.ChkBox_BkgRvrs.Enabled = bSrcInland
            Me.ChkBox_BkgRvrs.Value = bSrcInland
            cbSourceHasLand = bSrcLand
            Me.ChkBox_BkgLand.Value = bSrcLand
            If bSrcOcean Then
                Me.COptBt_OcnSrce.Value = True
                Me.COptBt_BgANone.Value = True
            Else
                Me.COptBt_BgSNone.Value = True
                If .GetSettingsBackgroundDefaultNeeded _
                   And .GetSettingsBackgroundDefaultType <> peOBJ_MTYPES_BGSMODE_FRAME Then
                    Me.COptBt_OcnAuto.Value = True
                Else
                    Me.COptBt_BgANone.Value = True
                End If
            End If
            Me.ChkBox_BkgFrme.Value = .GetSettingsBackgroundDefaultNeeded _
                And (.GetSettingsBackgroundDefaultType = peOBJ_MTYPES_BGSMODE_FRAME _
                     Or .GetSettingsBackgroundDefaultType = peOBJ_MTYPES_BGSMODE_OCEANFRAME)
        '-- neighbours proposal on by default ; on a full selection the sibling sets
        '   are empty by construction, no conditional disabling needed
            Me.ChkBox_NghbVis.Value = True
            Set .Parent = ThisWorkbook.Maps.ActiveMap
            Set .ParentMap = .Parent
            .SetPaddedIDLengthFromSettings
        End With
        
        FillLanguagesCombo
             
    '-- Sets groups combos and related controls
        cbCBoxChangedFromCode = True
        CmbBox_LGpSltn.ListIndex = -1
        CmbBox_GrpSltn.Clear
        LabelC_GrpSltn.Enabled = False
        CmbBox_GrpSltn.Enabled = False
        cbCBoxChangedFromCode = False

        FrameC_GrpSltn.Enabled = True
        LabelC_LGpSltn.Visible = True
        LabelC_LGpSltn.Enabled = True
        CmbBox_LGpSltn.Visible = True
        CmbBox_LGpSltn.Enabled = True
        LabelC_GrpSltn.Visible = True
        CmbBox_GrpSltn.Visible = True

        '-- Rebuilds the lists on the chosen source : only those indexing its topmost-level
        '   code space survive. Must run before the 'Source groups' toggle below, which
        '   works on index 0
        FillGroupsListsCombo


        '-- 'Source groups' entry : offered only when the source declares static groups -
        '   on an ungrouped source it would just duplicate 'No group'. Sits at index 0 ;
        '   the toggle is idempotent across map changes within the open form
        cbCBoxChangedFromCode = True
        If cbAreGroupsStatic Then
            If CmbBox_LGpSltn.List(0, peCTL_CLSTBX_COLINDX_ALLUFS_DFLTKEYCOL) <> csSOURCEGROUPSKEY Then
                CmbBox_LGpSltn.AddItem GetText("UFM_UFMCHOIC_CTL_VLUE_GRPSSOURCE"), 0
                CmbBox_LGpSltn.List(0, peCTL_CLSTBX_COLINDX_ALLUFS_DFLTKEYCOL) = csSOURCEGROUPSKEY
            End If
        Else
            If CmbBox_LGpSltn.List(0, peCTL_CLSTBX_COLINDX_ALLUFS_DFLTKEYCOL) = csSOURCEGROUPSKEY Then _
                CmbBox_LGpSltn.RemoveItem 0
        End If
        cbCBoxChangedFromCode = False

        If cbAreGroupsStatic Then CmbBox_LGpSltn.ListIndex = 0    ''Source groups' sits at index 0
                
    '-- Activates selection ComboBoxes
        SelectionFrameVisibility cbIsLoadedTreeview
                        
    '-- The lands outside the perimeter follow the selection : nothing is selected yet
        SyncSourceLandsAvailability

    End If

    Exit Sub
    
ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, Me.Name & ".CmbBox_MapChce_Change", Err.Description, Erl

End Sub

Private Sub CmbBox_LGpSltn_Change()

    On Error GoTo ErrH:

Dim sGrpsListCode As String
Dim i             As Integer

    If cbCBoxChangedFromCode Then Exit Sub
    
'---- Initializes cmxMpSrcSht.GroupsListsSheetCodeName
    cmxMpSrcSht.GroupsListsSheetCodeName = _
        CmbBox_LGpSltn.List(CmbBox_LGpSltn.ListIndex, peCTL_CLSTBX_COLINDX_ALLUFS_DFLTKEYCOL)

'---- (Re)initiliazes uf control properties
    LabelC_GrpSltn.Visible = True
    LabelC_GrpSltn.Enabled = False
    CmbBox_GrpSltn.Visible = True
    CmbBox_GrpSltn.Enabled = False
    
    'Resets CmbBox_GrpSltn
    cbCBoxChangedFromCode = True
    CmbBox_GrpSltn.Clear
    cbCBoxChangedFromCode = False

    'Resets combobox if 'Deselect' item was selected
    If CmbBox_LGpSltn.List( _
     CmbBox_LGpSltn.ListIndex, peCTL_CLSTBX_COLINDX_ALLUFS_DFLTKEYCOL) = vbNullString Then
        cbCBoxChangedFromCode = True
        CmbBox_LGpSltn.ListIndex = -1
        CmbBox_GrpSltn.Clear
        LabelC_GrpSltn.Enabled = False
        CmbBox_GrpSltn.Enabled = False
        cbCBoxChangedFromCode = False
        ReleaseTree coTrvw
        Set coTrvw = Nothing
        cbIsLoadedTreeview = False
        SelectionFrameVisibility cbIsLoadedTreeview
        Exit Sub
    End If


'---- Routes on the chosen mode : source groups / no group / a groups list.
'     Each branch posts the choice on the wizard state (AreGroupsStatic + GroupID)
'     DrawMap reads the choice, not the source default

    ' 'Source groups' is selected : the source's own static groups drive the tree
    If CmbBox_LGpSltn.List( _
      CmbBox_LGpSltn.ListIndex, peCTL_CLSTBX_COLINDX_ALLUFS_DFLTKEYCOL) = csSOURCEGROUPSKEY Then
        cmxMpSrcSht.AreGroupsStatic = True
        '-- Empty GroupID (not G00) is what routes GetNewMapGroupedIDs onto the
        '   read-the-E-column branch (bStatic true, bGrpIsDflt false) - deliberate
        cmxMpSrcSht.GroupID = vbNullString
        cavSectorsGroups = cmxMpSrcSht.GetNewMapSectorsGroupsArray
        '-- a source without static groups degenerates to the single default-group
        '   tree, exactly like 'No group'
        cbAreGroupsDefined = Not fmodArraysFunctions.IsArrayEmpty(cavSectorsGroups)
        cbIsLoadedTreeview = DisplayTree
        SelectionFrameVisibility cbIsLoadedTreeview
        Exit Sub
    End If

    ' 'No group' is selected
    If CmbBox_LGpSltn.List( _
      CmbBox_LGpSltn.ListIndex, peCTL_CLSTBX_COLINDX_ALLUFS_DFLTKEYCOL) = csDEFAULTGROUPID Then
        cmxMpSrcSht.AreGroupsStatic = False
        cmxMpSrcSht.GroupID = cmxMpSrcSht.MapIDsHandler.GetIDDefaultGroupID
        cavSectorsGroups = cmxMpSrcSht.GetNewMapSectorsGroupsArray ' Initializes cavSectorsGroups
        cbAreGroupsDefined = False
        cbIsLoadedTreeview = DisplayTree
        SelectionFrameVisibility cbIsLoadedTreeview
    Else
    '-- Adds groups : picking a list means dynamic grouping, whatever the source default
        cmxMpSrcSht.AreGroupsStatic = False
        sGrpsListCode = CmbBox_LGpSltn.List(CmbBox_LGpSltn.ListIndex, peCTL_CLSTBX_COLINDX_ALLUFS_DFLTKEYCOL)

    '-- A PARTITION offers a choice : the whole division, the first item, or one of its groups, which is what
    '   a sources group "world x Africa" of the catalogue names. The first item has an empty GroupID, which
    '   routes the dynamic N-ary branch. ListIndex is set with the flag up, so that the map is not drawn twice
        If cmxMpSrcSht.IsPartitionGrouping Then
            LabelC_GrpSltn.Enabled = True
            CmbBox_GrpSltn.Enabled = True
            FillGroupsCombo sGrpsListCode, bWholeDivisionFirst:=True
            cbCBoxChangedFromCode = True
            CmbBox_GrpSltn.ListIndex = 0
            cbCBoxChangedFromCode = False
            cmxMpSrcSht.GroupID = vbNullString
            cmxMpSrcSht.GroupLabel = vbNullString
            cavSectorsGroups = cmxMpSrcSht.GetNewMapSectorsGroupsArray
            cbAreGroupsDefined = Not fmodArraysFunctions.IsArrayEmpty(cavSectorsGroups)
            cbIsLoadedTreeview = DisplayTree
            SelectionFrameVisibility cbIsLoadedTreeview
            Exit Sub
        End If

        LabelC_GrpSltn.Enabled = True
        CmbBox_GrpSltn.Enabled = True
        FillGroupsCombo sGrpsListCode

    End If
    
    Exit Sub
    
ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, Me.Name & ".CmbBox_LGpSltn_Change", Err.Description, Erl

End Sub

Private Sub CmbBox_GrpSltn_Change()

    On Error GoTo ErrH:
   
Dim avGroupAndMapIntersection()

'---- A programmatic ListIndex is not a user choice : the caller that set it goes on to post
'     the state and draw the tree itself. Without this guard the PARTITION branch of
'     CmbBox_LGpSltn_Change drew twice - its own comment says the flag is raised for that
'     very reason, the test was simply never written. Same guard as the other combos
    If cbCBoxChangedFromCode Then Exit Sub
   
    If CmbBox_GrpSltn.ListIndex <> -1 Then

'---- Initializes cmxMpSrcSht.GroupID and cmxMpSrcSht.GroupLabel (GroupId and GroupLabel of selected group)
        cmxMpSrcSht.AreGroupsStatic = False 'a list group = dynamic mode (belt)
        cmxMpSrcSht.GroupID = CmbBox_GrpSltn.List(CmbBox_GrpSltn.ListIndex, peCTL_CLSTBX_COLINDX_ALLUFS_DFLTKEYCOL)
        cmxMpSrcSht.GroupLabel = CmbBox_GrpSltn
    
'---- Reinitializes TreeView if new group choice after a first  group choice
        If Not coTrvw Is Nothing Then
            coTrvw.NodesClear
            Set coTrvw = Nothing
        End If

'---- Reinitializes combobox or initializes tree for non static groups according to selection
        Select Case True
    
        Case CmbBox_GrpSltn.List(CmbBox_GrpSltn.ListIndex, peCTL_CLSTBX_COLINDX_ALLUFS_DFLTKEYCOL) = vbNullString
        '-- on a PARTITION an empty GroupID is not the absence of a choice, it is one : the whole
        '   division. GroupLabel has to go back to empty - the lines above have just copied the
        '   item's caption into it, and that caption would travel onto the map
            If cmxMpSrcSht.IsPartitionGrouping Then
                cmxMpSrcSht.GroupLabel = vbNullString
                cavSectorsGroups = cmxMpSrcSht.GetNewMapSectorsGroupsArray
                cbAreGroupsDefined = Not fmodArraysFunctions.IsArrayEmpty(cavSectorsGroups)
                cbIsLoadedTreeview = DisplayTree
                SelectionFrameVisibility cbIsLoadedTreeview
                Exit Sub
            End If

        '-- elsewhere it stays what it was : a deselection
            cbCBoxChangedFromCode = True
            CmbBox_GrpSltn.ListIndex = -1
            cbCBoxChangedFromCode = False
            Exit Sub
            
        '---- Displays treeview and activates selection ComboBoxes
        Case Else
            'No sectors of the new map in the selected group -> exits sub
            avGroupAndMapIntersection = _
                cmxMpSrcSht.GetNewMapGroupAndMapIntersection()
            If fmodArraysFunctions.IsArrayEmpty(avGroupAndMapIntersection) Then
                MsgBox GetText("UFM_UFMCHOIC_MSG_TEXT_CHANGEGROUP"), vbExclamation
                Exit Sub
            'otherwise displays tree
            Else
                '-- Whole map covered by the group -> the group discriminates nothing
                '   ask to confirm, or cancel and pick another group (reset the combo like 'Deselect').
                If cmxMpSrcSht.IsWholeMapInGroup(avGroupAndMapIntersection) Then
                    If MsgBox(GetText("UFM_UFMCHOIC_MSG_TEXT_WHOLEMAPINGROUP"), vbOKCancel + vbQuestion) = vbCancel Then
                        cbCBoxChangedFromCode = True
                        CmbBox_GrpSltn.ListIndex = -1
                        cbCBoxChangedFromCode = False
                        Exit Sub
                    End If
                End If
                cbAreGroupsDefined = True
                cavSectorsGroups = cmxMpSrcSht.GetNewMapSectorsGroupsArray ' Initializes cavSectorsGroups
                cbIsLoadedTreeview = DisplayTree
                SelectionFrameVisibility cbIsLoadedTreeview
            End If
        
        End Select
    
    End If

    Exit Sub

ErrH:
    If cbCBoxChangedFromCode Then
        fmodErrors_RaiseError Err.Number, Err.Source, Me.Name & ".CmbBox_GrpSltn_Change", Err.Description, Erl
    Else
        fmodErrors_DisplayError Err.Number, Err.Source, Me.Name & ".CmbBox_GrpSltn_Change", Err.Description, Erl
    End If
    
End Sub

Private Sub ChkBox_AllScts_Click()

    On Error GoTo ErrH:

Dim oRootNode   As gpcTreeNode

    If cbCBoxChangedFromCode Then Exit Sub

    cbCBoxChangedFromCode = True
    CmbBox_ByGroup = vbNullString
    CmbBox_ByGroup.ListIndex = -1
    CmbBox_ByLevel = vbNullString
    CmbBox_ByLevel.ListIndex = -1
    cbCBoxChangedFromCode = False
    
    If Not coTrvw Is Nothing Then
        For Each oRootNode In coTrvw.RootNodes
            SelectAll oRootNode, ChkBox_AllScts, -1
        Next
    End If
    SyncSourceLandsAvailability

    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, Me.Name & ".ChkBox_AllScts_Click", Err.Description, Erl
            
End Sub

Private Sub CmbBox_ByGroup_Change()

    On Error GoTo ErrH:

Dim oRootNode   As gpcTreeNode
Dim v           As Variant

    If cbCBoxChangedFromCode Then Exit Sub
    
    'Resets ChkBox_AllScts
    If Me.ChkBox_AllScts Then
        cbCBoxChangedFromCode = True
        ChkBox_AllScts = False
        cbCBoxChangedFromCode = False
    End If
    
    'Resets CmbBox_ByLevel
    cbCBoxChangedFromCode = True
    CmbBox_ByLevel.ListIndex = -1
    cbCBoxChangedFromCode = False

    'Resets combobox if 'Deselect' item was selected
    If CmbBox_ByGroup.List(CmbBox_ByGroup.ListIndex, peCTL_CLSTBX_COLINDX_ALLUFS_DFLTKEYCOL) = vbNullString Then
        For Each oRootNode In coTrvw.RootNodes
            SelectAll oRootNode, False, -1
        Next
        cbCBoxChangedFromCode = True
        CmbBox_ByGroup.ListIndex = -1
        cbCBoxChangedFromCode = False
        SyncSourceLandsAvailability
        Exit Sub
    End If
    
    'Checks selected items in treeview
    If Not coTrvw Is Nothing Then
        If CmbBox_ByLevel.ListIndex = -1 Then
            v = CmbBox_ByLevel.ListIndex
        Else
            v = CmbBox_ByLevel.List(CmbBox_ByLevel.ListIndex, peCTL_CLSTBX_COLINDX_ALLUFS_DFLTKEYCOL)
        End If
        For Each oRootNode In coTrvw.RootNodes
            SelectAll oRootNode, False, -1
            SelectAll oRootNode, True, v, _
                CmbBox_ByGroup.List(CmbBox_ByGroup.ListIndex, peCTL_CLSTBX_COLINDX_ALLUFS_DFLTKEYCOL)
        Next
    End If
    SyncSourceLandsAvailability
    
    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, Me.Name & ".CmbBox_ByGroup_Change", Err.Description, Erl

End Sub

Private Sub CmbBox_ByLevel_Change()

    On Error GoTo ErrH:

Dim oRootNode   As gpcTreeNode

    If cbCBoxChangedFromCode Then Exit Sub
    
'---- Resets ChkBox_AllScts
    If ChkBox_AllScts Then
        cbCBoxChangedFromCode = True: ChkBox_AllScts = False: cbCBoxChangedFromCode = False
    End If
        
'---- Resets CmbBox_ByGroup
    cbCBoxChangedFromCode = True: CmbBox_ByGroup.ListIndex = -1: cbCBoxChangedFromCode = False
    
'---- Resets combobox if 'Deselect' item was selected
    If CmbBox_ByLevel.List(CmbBox_ByLevel.ListIndex, peCTL_CLSTBX_COLINDX_ALLUFS_DFLTKEYCOL) = vbNullString Then
        For Each oRootNode In coTrvw.RootNodes
            SelectAll oRootNode, False, -1
        Next
        cbCBoxChangedFromCode = True: CmbBox_ByLevel.ListIndex = -1: cbCBoxChangedFromCode = False
        SyncSourceLandsAvailability
        Exit Sub
    End If

'---- Checks selected items in treeview
    If Not coTrvw Is Nothing Then
        For Each oRootNode In coTrvw.RootNodes
            SelectAll oRootNode, False, -1
            SelectAll oRootNode, True, _
                CmbBox_ByLevel.List(CmbBox_ByLevel.ListIndex, peCTL_CLSTBX_COLINDX_ALLUFS_DFLTKEYCOL)
        Next
    End If
    SyncSourceLandsAvailability
    
    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, Me.Name & ".CmbBox_ByLevel_Change", Err.Description, Erl
       
End Sub

'----------------------------------------------------------
'-- Purpose       : Language changed : the tree and the group labels are read again in it
'-- Prerequisites : none
'-- Invoked       : event
'-- Args          : none
'-- N.B           : InvalidateSourceArrays is mandatory - ParentedIDToLongLabel holds localized
'                   labels, and its own N.B. says a language change must drop it
'-- N.B           : the tree is rebuilt only when there is one. Filling the combo assigns
'                   ListIndex, which fires this event, and at that moment the groups combos have
'                   not run yet : GetNewMapGroupsBySourceID would be asked for a groups list whose
'                   codename is still empty, and the resolver raises on it
'----------------------------------------------------------
Private Sub CmbBox_LangSlt_Change()

    On Error GoTo ErrH:

    If CmbBox_LangSlt.ListIndex < 0 Then Exit Sub
    cmxMpSrcSht.WizardLanguage = CStr(CmbBox_LangSlt.List( _
        CmbBox_LangSlt.ListIndex, peCTL_CLSTBX_COLINDX_ALLUFS_DFLTKEYCOL))
    cmxMpSrcSht.InvalidateSourceArrays

    If Not cbIsLoadedTreeview Then Exit Sub
    cbIsLoadedTreeview = DisplayTree
    SelectionFrameVisibility cbIsLoadedTreeview

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, Me.Name & ".CmbBox_LangSlt_Change", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : The auto-proposal switch : re-ticked -> propose over the whole tree ;
'                   unticked -> clear every greyed node (hand-greying stays possible)
'-- Prerequisites : none
'-- Invoked       : control event
'-- Args          : none
'----------------------------------------------------------
Private Sub ChkBox_NghbVis_Change()

    On Error GoTo ErrH:

    If coTrvw Is Nothing Then Exit Sub
    If coTrvw.RootNodes.Count = 0 Then Exit Sub
    RecomputeNeighboursBranch coTrvw.RootNodes(1), Not Me.ChkBox_NghbVis.Value
    SyncSourceLandsAvailability

    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, Me.Name & ".ChkBox_NghbVis_Change", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : A checkbox changed in the tree : recomputes the neighbour (greyed) proposal for the
'                   siblings of the clicked node, then decides whether the lands outside the perimeter may
'                   be drawn
'-- N.B           : siblings of the immediate parent only, so the adjustments made by hand elsewhere
'                   survive
'-- Prerequisites : the auto-proposal box governs recomputes ; manual greying never
'                   triggers one
'-- Invoked       : gpcTreeView event (WithEvents)
'-- Args          : oNode - the clicked node, its new Checked already set
'----------------------------------------------------------
Private Sub coTrvw_NodeCheckChanged(ByVal oNode As gpcTreeNode)

    On Error GoTo ErrH:

Dim oChild As gpcTreeNode

    If oNode.Checked = peFCT_TRNODE_CHCKMDE_GREYED Then
    '-- a manual greying is the user's own adjustment : nothing to recompute. But a group has no geometry :
    '   greying its node makes the whole branch a neighbour context, carried by the direct children. Deeper
    '   descendants are cleared, or they would still travel as a selection
        If IsGroupNodeKey(oNode.Key) Then
            If Not oNode.ChildNodes Is Nothing Then
                For Each oChild In oNode.ChildNodes
                    oChild.SetCheckedCascade peFCT_TRNODE_CHCKMDE_UNCHECKED
                    oChild.Checked = peFCT_TRNODE_CHCKMDE_GREYED
                Next
            End If
        End If
    ElseIf Me.ChkBox_NghbVis.Value Then
        If Not oNode.parentNode Is Nothing Then RecomputeNeighboursSiblings oNode.parentNode
    End If

'---- one exit for every click : the coverage may have changed, whichever branch ran
    SyncSourceLandsAvailability

    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, Me.Name & ".coTrvw_NodeCheckChanged", Err.Description, Erl

End Sub

Private Sub CmdBtn_DrawMap_Click()
    Unload Me
End Sub


'----------------------------------------------------------
' Methods
'----------------------------------------------------------

'----------------------------------------------------------
'-- Purpose       : (Re)fills the groups-lists combo, keeping only the lists whose code
'                   space matches the map's topmost level, then the 'No group' and
'                   'Deselect' items.
'                   An undeclared source or an undeclared list matches nothing.
'                   Before any source is picked, every list is offered.
'-- Prerequisites : cmxMpSrcSht set (its source identity may still be empty)
'-- Invoked       : Me>CmbBox_MapChce_Change, >UserForm_Activate
'-- Args          : none
'----------------------------------------------------------
Private Sub FillGroupsListsCombo()

    On Error GoTo ErrH:

Dim avLists()       As Variant
Dim sCodeSpace      As String
Dim sListCodeName   As String
Dim bOffered        As Boolean
Dim bSourcePicked   As Boolean
Dim lGroupWidth     As Long
Dim i               As Long
Const iLABEL        As Long = 0
Const iCodeName     As Long = 1

    '-- no source picked yet (form just activated) : no filtering, every list is offered.
    '   Same guard covers the group-width test below : PaddedIDLength is 0 until a source is picked
    bSourcePicked = (Len(cmxMpSrcSht.SourceSheetName) > 0)
    If bSourcePicked Then
        sCodeSpace = cmxMpSrcSht.GetSettingsCodeSpaceOfLevel(1)
        lGroupWidth = cmxMpSrcSht.PaddedIDLength      'group prefix = SourceID width, by definition (DefineIDLengths)
    End If
    avLists = ThisWorkbook.Maps.MapsGroupsListSheet.GetAvailableGroupsLists

    cbCBoxChangedFromCode = True
    With CmbBox_LGpSltn
        .Clear
        For i = LBound(avLists, 1) To UBound(avLists, 1)
            sListCodeName = Trim$(CStr(avLists(i, iCodeName)))
            '-- GetAvailableGroupsLists always returns at least one row : skip it when the
            '   add-in carries no groups list at all
            If Len(sListCodeName) > 0 Then
                If Not bSourcePicked Then
                    bOffered = True
                Else
                    '-- an undeclared side matches nothing : GroupsListKeyColumnHeader answers empty
                    '   both when the source declares no space and when the list declares none
                    bOffered = Len(ThisWorkbook.Maps.MapsGroupsListSheet.GroupsListKeyColumnHeader( _
                                sListCodeName, sCodeSpace)) > 0
                End If

                '-- ... and the GroupIDs must fit the map's group prefix. PadGroupID leaves an
                '   over-long code untouched by contract, so a wider list mints GroupedIDs that
                '   match no source row and the map draws with zero sector. Same family as the code space - a silent
                '   incompatibility - so the same visible outcome : the list is not offered
                If bOffered And lGroupWidth > 0 Then
                    bOffered = (ThisWorkbook.Maps.MapsGroupsListSheet.GroupsListMaxGroupIDLength( _
                                    sListCodeName) <= lGroupWidth)
                End If
                If bOffered Then
                    .AddItem avLists(i, iLABEL)
                    .List(.ListCount - 1, peCTL_CLSTBX_COLINDX_ALLUFS_DFLTKEYCOL) = sListCodeName
                End If
            End If
        Next i
        '-- Adds 'No group' item
        .AddItem GetText("UFM_UFMCHOIC_CTL_VLUE_GRPSNOGROUP")
        .List(.ListCount - 1, peCTL_CLSTBX_COLINDX_ALLUFS_DFLTKEYCOL) = csDEFAULTGROUPID
        '-- Adds 'Deselect' item
        .AddItem GetText("UFM_UFMCHOIC_CTL_VLUE_MLTINOSELECTION")
        .List(.ListCount - 1, peCTL_CLSTBX_COLINDX_ALLUFS_DFLTKEYCOL) = vbNullString
    End With
    cbCBoxChangedFromCode = False

    Exit Sub

ErrH:
    '-- capture first : the flag reset below must not be what Err reports
    Dim lErrN As Long, sErrSrc As String, sErrDesc As String, lErrLine As Long
    lErrN = Err.Number: sErrSrc = Err.Source: sErrDesc = Err.Description: lErrLine = Erl
    cbCBoxChangedFromCode = False
    fmodErrors_DisplayError lErrN, sErrSrc, Me.Name & ".FillGroupsListsCombo", sErrDesc, lErrLine

End Sub

'----------------------------------------------------------
'-- Purpose       : Builds the sectors tree in a gpcTreeView : root = map label, then group
'                   nodes (level 0) and sector nodes (level >= 1, added by depth via a dictionary
'                   of collections), sorted alphabetically.
'-- Prerequisites : cavSectorsGroups must be defined.
'-- Invoked       : Me>CmbBox_GrpSltn_Change, >CmbBox_LGpSltn_Change
'-- Args          : none
'-- Returns       : True
'----------------------------------------------------------
Private Function DisplayTree() As Boolean

    On Error GoTo ErrH:

Dim dctColl         As gpcDictionary
Dim c               As Collection
Dim oRootNode       As gpcTreeNode
Dim oNode           As gpcTreeNode
Dim avGroupedIDs()  As Variant
Dim vDctItem        As Variant, vCollItem As Variant
Dim sRootLabel      As String
Dim sParentKey      As String, sNodeKey As String
Dim iLvl            As Integer
Dim i               As Long
'For those constants see ceARR_MAPSRC_COL_SCTRSIDS enum in mxMapSourceSheet
Const iGROUPEDID    As Integer = 1
Const iGROUPID      As Integer = 2
Const iPARENTNODEID As Integer = 3
Const iLEVEL        As Integer = 4
Const iLONGLABEL    As Integer = 5


'---- Initializes TreeView properties
'     the previous tree is released first, whatever the path that leads here (Me>ReleaseTree)
    ReleaseTree coTrvw
    Set coTrvw = New gpcTreeView
    sRootLabel = csMapLabel 'Default map label
    With coTrvw
        Set .TreeControl = FrameC_TreeCtl
        Call .NodesClear
        .CheckBoxes(bTriState:=True) = True
    End With

'---- Initalizes Treeview
        
    '-- Adds root node
    Set oRootNode = coTrvw.AddRoot(sKey:=csMAPROOT, vCaption:=sRootLabel)
    
    avGroupedIDs = cmxMpSrcSht.GetNewMapGroupedIDs

    '-- Above the threshold, sector nodes are born collapsed (roots and groups above
    '   stay expanded : the tree opens partially folded)
    coTrvw.DefaultExpanded = _
        (UBound(avGroupedIDs, 1) - LBound(avGroupedIDs, 1) + 1) <= ciTREE_EXPANDED_MAX

    
    '-- Adds groups nodes (level 0) or default group ID if no groups are defined
    If cbAreGroupsDefined Then
        For i = LBound(cavSectorsGroups, 1) To UBound(cavSectorsGroups, 1)
            sNodeKey = cavSectorsGroups(i, ciGRP_ID)
            Set oNode = oRootNode.AddChild(sNodeKey, cavSectorsGroups(i, ciGRP_SHORTLABEL))
        Next i
    Else
        sNodeKey = cmxMpSrcSht.MapIDsHandler.GetIDDefaultGroupID
        Set oNode = oRootNode.AddChild(sNodeKey, GetText("PJT_SECTGRPS_OBJ_LBEL_NOGROUPTREEROOT"))
    End If
        
    '-- Adds sectors nodes (level>=1) using a dictionary of collections of nodes of a given depth level
    Set dctColl = New gpcDictionary
    avGroupedIDs = fmodArraysFunctions.SortedRowsByTextColumn(avGroupedIDs, iLONGLABEL)
        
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
            avGroupedIDs(i, iLONGLABEL))
    Next

    '-- levels depends on sectors hierarchy in source map : never loop 1 To N, walk the keys actually present, ascending
    Dim avLevels As Variant
    avLevels = dctColl.Keys
    fmodArraysFunctions.SortVectorAscending avLevels
    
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
    cbIsLoadedTreeview = True
    SyncSourceLandsAvailability
     
    DisplayTree = True
    
    Exit Function
    
ErrH:
    '-- capture first : any statement here would reset Err
    Dim lErrN As Long, sErrSrc As String, sErrDesc As String, lErrLine As Long
    lErrN = Err.Number: sErrSrc = Err.Source: sErrDesc = Err.Description: lErrLine = Erl
    '-- a bare #5 here is Nodes(sParentKey) on a key that was not created : the message names the pair
    If lErrN = 5 Then sErrDesc = sErrDesc & _
        " [node '" & sNodeKey & "' asks for parent '" & sParentKey & "']"
    fmodErrors_RaiseError lErrN, sErrSrc, Me.Name & ".DisplayTree", sErrDesc, lErrLine
    
End Function

'----------------------------------------------------------
'-- Purpose       : Releases a tree before it is replaced or dropped : clears its nodes and rendered
'                   controls, then unhooks it from its host frame
'-- Prerequisites : none - Nothing is a no-op
'-- Invoked       : Me>>CmbBox_GrpSltn_Change, >CmbBox_LGpSltn_Change, >CmbBox_MapChce_Change, >DisplayTree,
'                   >GetSelectedIDsArray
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
'-- Purpose       : Shows / hides the sector-selection frame (All / ByGroup / ByLevel) and, when
'                   shown, (re)fills the ByGroup and ByLevel comboboxes.
'-- Prerequisites : an initialized map source (cmxMpSrcSht).
'-- Invoked       : Me>CmbBox_GrpSltn_Change, >CmbBox_LGpSltn_Change, >CmbBox_MapChce_Change
'-- Args          : bShowFrame - True to show and fill the selection controls
'----------------------------------------------------------
Private Sub SelectionFrameVisibility(ByVal bShowFrame As Boolean)

    On Error GoTo ErrH:

    ChkBox_AllScts.Visible = bShowFrame
    CmbBox_ByGroup.Visible = IIf(bShowFrame, cbAreGroupsDefined, bShowFrame)
    LabelC_ByGroup.Visible = IIf(bShowFrame, cbAreGroupsDefined, bShowFrame)
    CmbBox_ByLevel.Visible = bShowFrame
    LabelC_ByLevel.Visible = bShowFrame

    cbCBoxChangedFromCode = True
    CmbBox_ByGroup.Clear
    CmbBox_ByLevel.Clear
    cbCBoxChangedFromCode = False
    
    If bShowFrame Then
    
        Dim n As Long
        
    '-- Initializes ByGroup selection ComboBox if group defined
        If cbAreGroupsDefined Then
            ' Adds groups
            For n = LBound(cavSectorsGroups, 1) To UBound(cavSectorsGroups, 1)
                CmbBox_ByGroup.AddItem cavSectorsGroups(n, ciGRP_LONGLABEL)
                CmbBox_ByGroup.List( _
                    n - IIf(LBound(cavSectorsGroups, 1) = 0, 0, 1), peCTL_CLSTBX_COLINDX_ALLUFS_DFLTKEYCOL) = _
                                                                                        cavSectorsGroups(n, ciGRP_ID)
            Next
            ' Adds 'Deselect' item
            CmbBox_ByGroup.AddItem GetText("UFM_UFMCHOIC_CTL_VLUE_MLTINOSELECTION")
            CmbBox_ByGroup.List(CmbBox_ByGroup.ListCount - 1, peCTL_CLSTBX_COLINDX_ALLUFS_DFLTKEYCOL) = vbNullString
        End If

    '-- Initializes ByLevel selection ComboBox
        For n = 0 To cmxMpSrcSht.LevelLabels.Count - 1
            CmbBox_ByLevel.AddItem cmxMpSrcSht.LevelLabels.Items()(n)
            CmbBox_ByLevel.List(n, peCTL_CLSTBX_COLINDX_ALLUFS_DFLTKEYCOL) = Val(cmxMpSrcSht.LevelLabels.Keys()(n)) + 1
        Next
        ' Adds 'Deselect' item
        CmbBox_ByLevel.AddItem GetText("UFM_UFMCHOIC_CTL_VLUE_MLTINOSELECTION")
        CmbBox_ByLevel.List(Me.CmbBox_ByLevel.ListCount - 1, peCTL_CLSTBX_COLINDX_ALLUFS_DFLTKEYCOL) = vbNullString

    End If
           
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, Me.Name & ".SelectionFrameVisibility", Err.Description, Erl
    
End Sub

'----------------------------------------------------------
'-- Purpose       : Recursively sets Checked = bValue on the tree descendants, filtered by depth
'                   level (iLvl ; -1 = all) and, optionally, by group key (sGroupID).
'-- Prerequisites : an existing treeview.
'-- Invoked       : Me>ChkBox_AllScts_Click, >CmbBox_ByGroup_Change, >CmbBox_ByLevel_Change ;
'                   mxMapFormatter>ScaleMap ; mxMapSourceSheet>TestMapDrawing
'-- Args          : oNode    - the node whose children to process
'                   bValue   - the Checked value to set
'                   iLvl     - max depth level to apply (-1 = all)
'                   sGroupID - optional group key to restrict to
'----------------------------------------------------------
Private Sub SelectAll( _
    ByVal oNode As gpcTreeNode, _
    ByVal bValue As Boolean, _
    ByVal iLvl As Integer, _
    Optional ByVal sGroupID)

    On Error GoTo ErrH:

Dim oNode2 As gpcTreeNode
Dim iRefLevl As Integer

    iRefLevl = Val(ThisWorkbook.Maps.ActiveMap.MapIDsHandler.SetIDLevelID(peLevel0))
               
    If Not oNode.ChildNodes Is Nothing Then
        For Each oNode2 In oNode.ChildNodes
            If IsMissing(sGroupID) Then
                If iLvl >= iRefLevl Then
                    If oNode2.Level > iLvl Then
                        Exit For
                    Else
                        oNode2.Checked = bValue
                        SelectAll oNode2, bValue, iLvl
                    End If
                Else
                    oNode2.Checked = bValue
                    SelectAll oNode2, bValue, -1
                End If
            Else
                If oNode2.Key = sGroupID Then
                    If iLvl >= iRefLevl Then
                        If oNode2.Level > iLvl Then
                            Exit For
                        Else
                            oNode2.Checked = bValue
                            SelectAll oNode2, bValue, iLvl
                        End If
                    Else
                        oNode2.Checked = bValue
                        SelectAll oNode2, bValue, -1
                    End If
                End If
            End If
        Next
    End If

    Exit Sub
    
ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, Me.Name & ".SelectAll", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Populates cavSelectedGroupedIDs (a GroupedID / Level pair per checked sector),
'                   which will be passed to mxMap>DrawMap through the MapSourceSheet.
'-- Prerequisites : None
'-- Invoked       : Me>UserForm_QueryClose
'-- Args          : oParentNode - the parent node to walk (start at the root)
'----------------------------------------------------------
Private Sub GetSelectedIDsArray(ByRef oParentNode As gpcTreeNode)

    On Error GoTo ErrH:

Dim oNode           As gpcTreeNode
Dim bIsGroupNode    As Boolean
Const iNODEKEY      As Integer = 1 'N.B: this constant must be equal to iGROUPEDID in mxMap>DrawMap
Const iNODELEVEL    As Integer = 2
    
    If oParentNode.Key = csMAPROOT Then
        ReDim cavSelectedGroupedIDs(0 To 0, iNODEKEY To iNODELEVEL)
        ReDim cavNeighbourIDs(0 To 0, iNODEKEY To iNODELEVEL)
        clNeighbourCount = 0
    End If
    
    bIsGroupNode = False
    If Not oParentNode.ChildNodes Is Nothing Then
        
        For Each oNode In oParentNode.ChildNodes
                        
            If oNode.Checked = peFCT_TRNODE_CHCKMDE_CHECKED Then
                bIsGroupNode = IsGroupNodeKey(oNode.Key) 'default group prefix is not treated as a group
                
                'Sectors nodes
                If bIsGroupNode = False And oNode.Key <> cmxMpSrcSht.MapIDsHandler.GetIDDefaultGroupID Then 'default group prefix is skipped
                    If clNodesCount > 0 Then fmodArraysFunctions.Redim2DDim1 cavSelectedGroupedIDs, 1
                    cavSelectedGroupedIDs(clNodesCount, iNODEKEY) = oNode.Key
                    cavSelectedGroupedIDs(clNodesCount, iNODELEVEL) = oNode.Level - 1
                    clNodesCount = clNodesCount + 1
                End If
            
            ElseIf oNode.Checked = peFCT_TRNODE_CHCKMDE_GREYED Then
                '-- greyed = neighbour (tri-state hijack) : collected as drawn, whether
                '   auto-proposed or hand-adjusted - what the user sees is what travels
                If Not IsGroupNodeKey(oNode.Key) _
                  And oNode.Key <> cmxMpSrcSht.MapIDsHandler.GetIDDefaultGroupID Then
                    If clNeighbourCount > 0 Then fmodArraysFunctions.Redim2DDim1 cavNeighbourIDs, 1
                    cavNeighbourIDs(clNeighbourCount, iNODEKEY) = oNode.Key
                    cavNeighbourIDs(clNeighbourCount, iNODELEVEL) = oNode.Level - 1
                    clNeighbourCount = clNeighbourCount + 1
                End If
            
            End If
        
            ' Recursive
            If Not oNode.ChildNodes Is Nothing Then GetSelectedIDsArray oNode
        
        Next oNode
    
    End If
    
    Exit Sub
    
ErrH:
    Dim lErrN As Long, sErrSrc As String, sErrDesc As String, lErrLine As Long
    lErrN = Err.Number: sErrSrc = Err.Source: sErrDesc = Err.Description: lErrLine = Erl
    On Error Resume Next
    ReleaseTree coTrvw
    Set coTrvw = Nothing
    On Error GoTo 0
    fmodErrors_RaiseError lErrN, sErrSrc, Me.Name & ".GetSelectedIDsArray", sErrDesc, lErrLine
    
End Sub

'----------------------------------------------------------
'-- Purpose       : True when a tree node key designates a group (level-0) node - groups
'                   have no source geometry of their own
'-- Prerequisites : cavSectorsGroups loaded when groups are defined
'-- Invoked       : Me>coTrvw_NodeCheckChanged, >GetSelectedIDsArray, >RecomputeNeighboursSiblings
'-- Args          : sKey - the node key
'----------------------------------------------------------
Private Function IsGroupNodeKey(ByVal sKey As String) As Boolean

    On Error GoTo ErrH:

Dim i As Long

    If Not cbAreGroupsDefined Then Exit Function
    For i = LBound(cavSectorsGroups, 1) To UBound(cavSectorsGroups, 1)
        If cmxMpSrcSht.MapIDsHandler.HasIDPrefix(cavSectorsGroups(i, ciGRP_ID), sKey) Then
            IsGroupNodeKey = True
            Exit Function
        End If
    Next

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, Me.Name & ".IsGroupNodeKey", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Applies the neighbour proposal to one sibling set : if the parent is
'                   unchecked and at least one child is checked (a selection read), every
'                   unchecked sibling turns greyed ; otherwise every greyed one is cleared
'-- Prerequisites : none
'-- Invoked       : Me>coTrvw_NodeCheckChanged, >RecomputeNeighboursBranch
'-- Args          : oParentNode - the parent whose children form the sibling set
'----------------------------------------------------------
Private Sub RecomputeNeighboursSiblings(ByRef oParentNode As gpcTreeNode)

    On Error GoTo ErrH:

Dim oSibling    As gpcTreeNode
Dim bAnyHead    As Boolean

    If oParentNode.ChildNodes Is Nothing Then Exit Sub

    If oParentNode.Checked <> peFCT_TRNODE_CHCKMDE_CHECKED Then
        For Each oSibling In oParentNode.ChildNodes
            If oSibling.Checked = peFCT_TRNODE_CHCKMDE_CHECKED _
              And Not IsGroupNodeKey(oSibling.Key) _
              And oSibling.Key <> cmxMpSrcSht.MapIDsHandler.GetIDDefaultGroupID Then
                bAnyHead = True
                Exit For
            End If
        Next
    End If

    For Each oSibling In oParentNode.ChildNodes
        If Not IsGroupNodeKey(oSibling.Key) _
          And oSibling.Key <> cmxMpSrcSht.MapIDsHandler.GetIDDefaultGroupID Then
            If bAnyHead Then
                If oSibling.Checked = peFCT_TRNODE_CHCKMDE_UNCHECKED Then oSibling.Checked = peFCT_TRNODE_CHCKMDE_GREYED
            Else
                If oSibling.Checked = peFCT_TRNODE_CHCKMDE_GREYED Then oSibling.Checked = peFCT_TRNODE_CHCKMDE_UNCHECKED
            End If
        End If
    Next

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, Me.Name & ".RecomputeNeighboursSiblings", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Recomputes the neighbour proposal over a whole branch (box re-ticked),
'                   or clears every greyed node of the branch (box unticked)
'-- Prerequisites : none
'-- Invoked       : Me>ChkBox_NghbVis_Change
'-- Args          : oParentNode - branch root ; bClear - True clears instead of proposing
'----------------------------------------------------------
Private Sub RecomputeNeighboursBranch(ByRef oParentNode As gpcTreeNode, ByVal bClear As Boolean)

    On Error GoTo ErrH:

Dim oNode As gpcTreeNode

    If oParentNode.ChildNodes Is Nothing Then Exit Sub

    If bClear Then
        For Each oNode In oParentNode.ChildNodes
            If oNode.Checked = peFCT_TRNODE_CHCKMDE_GREYED Then oNode.Checked = peFCT_TRNODE_CHCKMDE_UNCHECKED
        Next
    Else
        RecomputeNeighboursSiblings oParentNode
    End If

    For Each oNode In oParentNode.ChildNodes
        If Not oNode.ChildNodes Is Nothing Then RecomputeNeighboursBranch oNode, bClear
    Next

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, Me.Name & ".RecomputeNeighboursBranch", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Offers the lands outside the perimeter (ChkBox_BkgLand) only when the source carries
'                   some and the selection covers the whole source - neighbours included
'-- Prerequisites : cbSourceHasLand set by CmbBox_MapChce_Change
'-- Invoked       : Me>ChkBox_AllScts_Click, >ChkBox_NghbVis_Change, >CmbBox_ByGroup_Change,
'                   >CmbBox_ByLevel_Change, >CmbBox_MapChce_Change, >coTrvw_NodeCheckChanged, >DisplayTree
'-- Args          : none
'-- N.B           : around a partial drawing, the lands outside the perimeter would frame a gap. The box
'                   keeps its value while greyed ; UserForm_QueryClose applies it only when enabled
'-- N.B           : Checked set from code raises no event (gpcTreeNode) : every caller that changes the
'                   selection from code calls this itself
'----------------------------------------------------------
Private Sub SyncSourceLandsAvailability()

    On Error GoTo ErrH:

Dim bCovered As Boolean

    If cbSourceHasLand And Not coTrvw Is Nothing Then
        If coTrvw.RootNodes.Count > 0 Then bCovered = IsSourceExtentCovered(coTrvw.RootNodes(1))
    End If
    Me.ChkBox_BkgLand.Enabled = bCovered

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, Me.Name & ".SyncSourceLandsAvailability", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Whether a node's whole area is drawn : the node itself drawn - ticked (selection) or
'                   greyed (neighbour) -, or every one of its children covered
'-- Prerequisites : none
'-- Invoked       : Me>IsSourceExtentCovered, >SyncSourceLandsAvailability
'-- Args          : oNode - the node ; the root covers the whole source
'-- Returns       : True when nothing under the node is left undrawn
'-- N.B           : a drawn node stops the descent : a region drawn at its own level covers its
'                   departments. Groups and the root have no geometry, but a ticked one cascades to its
'                   children, so the same rule holds for them
'-- N.B           : stops at the first uncovered child - cheap on a partial selection, and a full one is
'                   decided at the first level
'----------------------------------------------------------
Private Function IsSourceExtentCovered(ByVal oNode As gpcTreeNode) As Boolean

    On Error GoTo ErrH:

Dim oChild As gpcTreeNode

    If oNode.Checked = peFCT_TRNODE_CHCKMDE_CHECKED Or oNode.Checked = peFCT_TRNODE_CHCKMDE_GREYED Then
        IsSourceExtentCovered = True
        Exit Function
    End If
    If oNode.ChildNodes Is Nothing Then Exit Function

    For Each oChild In oNode.ChildNodes
        If Not IsSourceExtentCovered(oChild) Then Exit Function
    Next oChild
    IsSourceExtentCovered = True

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, Me.Name & ".IsSourceExtentCovered", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Opens the wizard on the groups list and group a catalogue sources group names
'-- Prerequisites : called after ResetNewMapVariables
'-- Invoked       : Me>UserForm_Activate
'-- Args          : none
'-- N.B           : the slots are read and cleared at once : one hand-off, one use. A slot left
'                   standing would arm the next map drawn in the session
'-- N.B           : ListIndex is set with cbCBoxChangedFromCode down, deliberately :
'                   CmbBox_LGpSltn_Change is what routes PARTITION/TAGS, builds cavSectorsGroups
'                   and draws the tree. Raising the flag would leave the wizard armed on paper and
'                   empty on screen - and that flag protects the other combo, whose Change would
'                   undo the source identity just inherited
'----------------------------------------------------------
Private Sub PreArmGroupsFromCatalogue()

    On Error GoTo ErrH:

Dim sListCode   As String, sGroupID As String
Dim bFound      As Boolean
Dim i           As Long

    sListCode = ThisWorkbook.Maps.PreArmedGroupsListCodeName
    sGroupID = ThisWorkbook.Maps.PreArmedGroupID
    ThisWorkbook.Maps.PreArmedGroupsListCodeName = vbNullString
    ThisWorkbook.Maps.PreArmedGroupID = vbNullString
    If Len(sListCode) = 0 Then Exit Sub

    With CmbBox_LGpSltn
        For i = 0 To .ListCount - 1
            If .List(i, peCTL_CLSTBX_COLINDX_ALLUFS_DFLTKEYCOL) = sListCode Then
                .ListIndex = i
                bFound = True
                Exit For
            End If
        Next i
    End With

'---- a sources group the panel offered whose list the wizard refuses is a contradiction between two
'     filters that must say the same thing. Visible, never a silent fallback onto 'no group'
    If Not bFound Then
        MsgBox ThisWorkbook.Maps.MapsLocalizer.GetTextWith("UFM_UFMCHOIC_MSG_TEXT_PREARMEDLISTREFUSED", _
                   ThisWorkbook.Maps.MapsGroupsListSheet.GroupsListTitle(sListCode)), vbExclamation
        Exit Sub
    End If

'---- the group, only where the combo is enabled
    If Len(sGroupID) = 0 Then Exit Sub
    If Not CmbBox_GrpSltn.Enabled Then Exit Sub

    With CmbBox_GrpSltn
        For i = 0 To .ListCount - 1
            If .List(i, peCTL_CLSTBX_COLINDX_ALLUFS_DFLTKEYCOL) = sGroupID Then
                .ListIndex = i
                Exit For
            End If
        Next i
    End With

    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, Me.Name & ".PreArmGroupsFromCatalogue", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Fills the group combo from a groups list, optionally headed by the
'                   'whole division' item
'-- Prerequisites : the list resolves
'-- Invoked       : Me>CmbBox_LGpSltn_Change
'-- Args          : sGrpsListCode       - the groups list
'                   bWholeDivisionFirst - True on a PARTITION : prepends an item whose key is the
'                                         empty GroupID, i.e. the division taken whole
'-- N.B           : rows are addressed by .ListCount - 1, never by the array index : with an item
'                   prepended, "i - 1" would write every key one row too high. Same idiom as
'                   FillGroupsListsCombo
'----------------------------------------------------------
Private Sub FillGroupsCombo(ByVal sGrpsListCode As String, _
                            Optional ByVal bWholeDivisionFirst As Boolean = False)

    On Error GoTo ErrH:

Dim avTmp()
Dim sGrpTransCode   As String
Dim oGrpTransWbk    As Workbook
Dim i               As Long

    sGrpTransCode = ThisWorkbook.Maps.MapsGroupsListSheet _
                        .GroupsListTranslationSheetCodeName(sGrpsListCode)
    Set oGrpTransWbk = ThisWorkbook.Maps.MapsGroupsListSheet.GroupsListTranslationWorkbook(sGrpsListCode)
    avTmp = ThisWorkbook.Maps.MapsGroupsListSheet.GetGroupsList(sGrpsListCode)

    With CmbBox_GrpSltn
        If bWholeDivisionFirst Then
            .AddItem GetText("UFM_UFMCHOIC_CTL_VLUE_GRPSWHOLEDIVISION")
            .List(.ListCount - 1, peCTL_CLSTBX_COLINDX_ALLUFS_DFLTKEYCOL) = vbNullString
        End If
        For i = LBound(avTmp, 1) To UBound(avTmp, 1)
            .AddItem ThisWorkbook.Maps.MapsLocalizer.GetLocalizedMapItemText( _
                oGrpTransWbk, sGrpTransCode, ThisWorkbook.Maps.MapsLocalizer.Language, _
                CStr(avTmp(i, peFCT_GLISTS_COLINDX_SOURCEID)), _
                peOBJ_MAPSRC_TXTTYPE_SHORTGROUPLABEL, _
                avTmp(i, peFCT_GLISTS_COLINDX_SHORTLABEL))  'key=SourceID(E), native fallback=abbreviation(F)
            .List(.ListCount - 1, peCTL_CLSTBX_COLINDX_ALLUFS_DFLTKEYCOL) = _
                avTmp(i, peFCT_GLISTS_COLINDX_SOURCEID)
        Next i
    End With

    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, Me.Name & ".FillGroupsCombo", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Fills the language combo with the languages the map can be drawn in, the
'                   source's own first, and selects it
'-- Prerequisites : cmxMpSrcSht is resolved
'-- Invoked       : Me>UserForm_Activate
'-- Args          : none
'----------------------------------------------------------
Private Sub FillLanguagesCombo()

    On Error GoTo ErrH:

Dim avLangs As Variant
Dim av()    As Variant
Dim i       As Long

    CmbBox_LangSlt.Clear
    avLangs = ThisWorkbook.Maps.MapsLocalizer.GetSourceAvailableLanguages(cmxMpSrcSht)
    If Not IsArray(avLangs) Then Exit Sub

    ReDim av(LBound(avLangs) To UBound(avLangs), _
             peCTL_CLSTBX_COLINDX_ALLUFS_DFLTVALUECOL To peCTL_CLSTBX_COLINDX_ALLUFS_DFLTKEYCOL)
    For i = LBound(avLangs) To UBound(avLangs)
        av(i, peCTL_CLSTBX_COLINDX_ALLUFS_DFLTVALUECOL) = _
            ThisWorkbook.Maps.MapsLocalizer.GetLanguageLabel(CStr(avLangs(i)))
        av(i, peCTL_CLSTBX_COLINDX_ALLUFS_DFLTKEYCOL) = CStr(avLangs(i))
    Next i
    CmbBox_LangSlt.ColumnCount = 2
    CmbBox_LangSlt.List = av           'one assignment, never AddItem in a loop
    CmbBox_LangSlt.ListIndex = 0       'the source's own language comes first
    cmxMpSrcSht.WizardLanguage = CStr(avLangs(LBound(avLangs)))

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, Me.Name & ".FillLanguagesCombo", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Wrapper for ThisWorkbook.Maps.MapsLocalizer.GetText (optional language).
'-- Prerequisites : None
'-- Invoked       : Me>CmbBox_GrpSltn_Change, >CmbBox_MapChce_Change, >DisplayTree,
'                   >FillGroupsCombo, >FillGroupsListsCombo, >PreArmGroupsFromCatalogue,
'                   >SelectionFrameVisibility, >UserForm_QueryClose
'-- Args          : sStringID - the string ID
'                   sLang     - optional target language (default = UI language)
'-- Returns       : the localized text
'----------------------------------------------------------
Private Function GetText(ByVal sStringID As String, Optional ByVal sLang As String = "") As String

    On Error GoTo ErrH:
    
    GetText = ThisWorkbook.Maps.MapsLocalizer.GetText(sStringID, sLang)

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, Me.Name & ".GetText", Err.Description, Erl

End Function


