VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "mxSectorsGroups"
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
' Class name    : mxSectorsGroups
' Hierarchy     : ThisWorkbook > mxMaps > mxMap > mxSectorsGroups
' Purpose       : Collection of mxSectorsGroup objects (sector groups). Every map holds
'                 at least the default group. Also owns the per-token calculation settings
' Depends on    : mxSectorsGroup, mxSector, mxMap, mxMapIDsHandler, mxMapBackupSheet,
'                 mxMapSourceSheet, mxDataShapeType, mxDataShapeTypeToken, gpcTable
'
'------------------------------------------------------------------------------


'--------------------------------------
' Enumerations
'--------------------------------------
' Private Enum ceTBL_LSKEYS_SCTSGRPS_BACKUP                                             : 1-based lists keys of the backup gpcTable
' Private Enum ceTBL_LSKEYS_SCTSGRPS_CALCSETTINGS                                       : 1-based lists keys of the calc-settings gpcTable
' Public  Enum peFCT_UFFRMT_GRPCALCN_OPTIONS                                            : group calculation options (sum / average)
'--------------------------------------

'--------------------------------------
' Properties
'--------------------------------------
' EventsEnabled                         Boolean                             Read-Write  : suspends member events during a bulk add
' Count                                 Long                                Read-Only   : sector groups count
' NewEnum                               IUnknown                            Read-Only   : enumerator for For Each (hidden member)
' Parent                                mxMap                               Read-Write  : write-once
' ParentMap                             mxMap                               Read-Write  : also wires MapIDsHandler
' Item                                  mxSectorsGroup                      Read-Only   : by index or InstanceUID (default member)
' MapIDsHandler                         mxMapIDsHandler                     Read-Only   : set through ParentMap
' CalcSettings                          gpcTable                            Read-Write  : per-token calculation settings table
'--------------------------------------

'--------------------------------------
' Methods
'--------------------------------------
' Public  Add                           (ByVal sGrpID As String)                        : creates and registers one empty group
' Public  Remove                        (ByVal vIndexOrInstanceUID As Variant)          : unparents and removes one group
' Public  Clear                         ()                                              : unparents all and resets the collection
' Public  Rename                        (ByVal sOldGroupID As String, _
'                                       ByVal sNewGroupID As String)                    : re-creates a group under a new ID
' Public  InitStatic                    ()                                              : builds groups from the source GroupId column
' Public  InitDynamic                   (ByVal sGrpListShtName As String, _
'                                       ByVal sSelectedGroupID As String)               : builds the selected group plus the out-group
' Public  Load                          ()                                              : rebuilds groups from the backup sheet
' Public  SaveToSheet                   ()                                              : persists group labels to the backup sheet
' Public  SetGroupsMembers              ()                                              : assigns each sector to its group
' Public  SetGroupsDimensions           ()                                              : sizes every group then saves dimensions
' Private SaveGroupsDimensionsToSheet   ()                                              : persists group dimensions to the backup
' Private LoadGroupsDimensions          ()                                              : restores group dimensions from the backup
' Public  FollowMapGeometry             (8 x ByVal Double)                              : carries the group boxes along a map move or resize
' Public  SyncCalcSettings              ()                                              : keeps the settings of the tokens still there, seeds the new ones
' Public  WeightColumns                 () As gpcDictionary                             : each weighted token -> the data column of its weight
' Public  RepointWeights                (ByVal dctWeightColumns As gpcDictionary)       : each weight follows its column into rebuilt tokens
' Public  SaveCalcSettings              ()                                              : persists the calc settings table
' Public  LoadCalcSettings              ()                                              : restores the calc settings table
' Public  SetCalcMode                   (ByVal sDShpTypeTokenID As String, _
'                                       ByVal vCalcMode As Variant)                     : sets a token calc mode (sum / average)
' Public  SetCalcLevel                  (ByVal sDShpTypeTokenID As String, _
'                                       ByVal vValue As Variant)                        : sets a token calc level
' Public  GetCalcLevel                  (ByVal sDShpTypeTokenID As String) As Variant   : reads a token calc level
' Public  SetCalcWeightToken            (ByVal sDShpTypeTokenID As String, _
'                                       ByVal sWeightTokenID As String)                 : sets the weight token of a weighted average
' Public  GetCalcWeightToken            (ByVal sDShpTypeTokenID As String) As String    : reads it ; "" when none

' Public  CalculateAllValues            ()                                              : recomputes every group value
' Public  CalculateValuesForDShpType    (ByVal sDShpTypeTokenID As String)              : recomputes group values for one token
' Public  RecalculateGroupValuesOfType  (ByVal sDShpTypeID As String)                   : recomputes one type's group values and shows them, groups only
' Private EraseGroupsKeysFromData       (Optional ByVal sDShpTypeTokenID As String)     : drops preexisting group values from Data
' Public  ModifyGroups                  (ByRef cLstBoxes As Collection, _
'                                       ByRef cTxtBoxes As Collection) As Integer       : applies the groups-modification form
' Public  ApplyGroupsAssignment         (ByVal avGroupRows As Variant, _
'                                        ByVal dctSectorGroupRow As gpcDictionary) _
'                                                                            As Integer : applies the groups-assignment form
' Private DeleteGroupsDataShapes        ()                                              : deletes the groups' data shapes and their attribute rows
' Private RenameSectorLevelObjects      ()                                              : renames the sector-level objects after their sector's group, table first
' Private FinishGroupsModification      ()                                              : the end both cases share : rename, save, relabel, measure, compute, draw, apply
' Public  DistinctGroupsAtLevel         (ByVal sLevel As String) As Integer             : how many distinct groups the sectors of one level belong to
' Private GetText                       (ByVal sStringID As String, _
'                                       Optional ByVal sLang As String = "") As String  : wrapper over MapsLocalizer.GetText
'--------------------------------------

Option Explicit
Option Base 1

'----- Class instance variable
Private ciSectorsGroups                 As Collection

'----- Class properties variables
Private cpEventsEnabled                 As Boolean
Private cpParent                        As mxMap
Private cpParentMap                     As mxMap
Private cpMapIDsHandler                 As mxMapIDsHandler
Private cpCalcSettings                  As gpcTable

'----- Class variables
Private coBackupTable                   As gpcTable    'the backup table read at load, rewritten at every save (gpcTable>ToSheet clears its previous block)

'----- Class enums
Private Enum ceTBL_LSKEYS_SCTSGRPS_BACKUP 'N.B: enum is 1-based as lists keys indexes in a gpcTable are 1-based
    ceLONGLABEL = 1
    ceSHORTLABEL
    cePSEUDODSHPID
    ceLABELSTORE
End Enum

Private Enum ceTBL_LSKEYS_SCTSGRPS_CALCSETTINGS 'N.B: enum is 1-based as lists keys indexes in a gpcTable are 1-based
    ceCALCMODE = 1
    ceCALCLEVEL
    ceCALCWEIGHTTOKEN
End Enum


'----------------------------------------------------------
' Public enumerations
'----------------------------------------------------------

Public Enum peFCT_UFFRMT_GRPCALCN_OPTIONS
    peFCT_UFFRMT_GRPCALCN_SUM = 1
    peFCT_UFFRMT_GRPCALCN_AVERAGE
    peFCT_UFFRMT_GRPCALCN_MEDIAN
    peFCT_UFFRMT_GRPCALCN_MINIMUM
    peFCT_UFFRMT_GRPCALCN_MAXIMUM
    peFCT_UFFRMT_GRPCALCN_COUNT
    peFCT_UFFRMT_GRPCALCN_WEIGHTEDAVERAGE
End Enum


'----------------------------------------------------------
' Properties
'----------------------------------------------------------

Public Property Get EventsEnabled() As Boolean
    EventsEnabled = cpEventsEnabled
End Property

Public Property Let EventsEnabled(ByVal NewEventsEnabled As Boolean)
    cpEventsEnabled = NewEventsEnabled
End Property

Public Property Get Count() As Long
    Count = ciSectorsGroups.Count
End Property

Public Property Get NewEnum() As IUnknown
Attribute NewEnum.VB_UserMemId = -4
   Set NewEnum = ciSectorsGroups.[_NewEnum]
End Property

''''''''''''''
' Parent
''''''''''''''
Public Property Set Parent(NewParent As mxMap)
    If (cpParent Is Nothing) Or (NewParent Is Nothing) Then Set cpParent = NewParent
End Property

Public Property Get Parent() As mxMap
    Set Parent = cpParent
End Property

''''''''''''''
' Item
''''''''''''''
Public Property Get Item(ByVal vIndexOrInstanceUID As Variant) As mxSectorsGroup
Attribute Item.VB_UserMemId = 0
    Set Item = ciSectorsGroups.Item(vIndexOrInstanceUID)
End Property

''''''''''''''
' ParentMap
''''''''''''''
Public Property Set ParentMap(ByVal mxParentMap As mxMap)
    Set cpParentMap = mxParentMap
    If mxParentMap Is Nothing Then
        Set MapIDsHandler = Nothing
    Else
        Set MapIDsHandler = mxParentMap.MapIDsHandler
    End If
End Property

Public Property Get ParentMap() As mxMap
    Set ParentMap = cpParentMap
End Property

''''''''''''''
' MapIDsHandler
''''''''''''''
Private Property Set MapIDsHandler(ByVal mxMapIDsHandler As mxMapIDsHandler)
    Set cpMapIDsHandler = mxMapIDsHandler
End Property

Public Property Get MapIDsHandler() As mxMapIDsHandler
    Set MapIDsHandler = cpMapIDsHandler
End Property

''''''''''''''
' CalcSettings
''''''''''''''
Public Property Set CalcSettings(mxTCalcSettings As gpcTable)
      Set cpCalcSettings = mxTCalcSettings
End Property

Public Property Get CalcSettings() As gpcTable
    Set CalcSettings = cpCalcSettings
End Property


'----------------------------------------------------------
' Methods
'----------------------------------------------------------

'----------------------------------------------------------
'-- Purpose       : Creates one empty group, wires it and registers it under its ID
'-- Prerequisites : Me>ParentMap is bound
'-- Invoked       : Me>InitDynamic, >InitStatic, >Load, >ModifyGroups, >ApplyGroupsAssignment, >Rename
'-- Args          : sGrpID = the group ID (= its InstanceUID)
'----------------------------------------------------------
Public Sub Add(ByVal sGrpID As String)
   
    On Error GoTo ErrH:
   
Dim mxSctGrp   As mxSectorsGroup
Dim bEvtsEnbld As Boolean
      
    bEvtsEnbld = Me.EventsEnabled
    EventsEnabled = False
       
    Set mxSctGrp = New mxSectorsGroup
    With mxSctGrp
        Set .Parent = Me
        Set .ParentMap = Me.ParentMap
        .InstanceUID = sGrpID
    End With
    ciSectorsGroups.Add mxSctGrp, mxSctGrp.InstanceUID
    Me.EventsEnabled = bEvtsEnbld
    
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxSectorsGroups.Add", Err.Description, Erl
    
End Sub

'----------------------------------------------------------
'-- Purpose       : Unparents and removes one group from the collection
'-- Prerequisites : the group exists (fail-loud otherwise)
'-- Invoked       : Me>Rename, >ApplyGroupsAssignment ; mxMap>DrawMap
'-- Args          : vIndexOrInstanceUID = index or key of the group
'----------------------------------------------------------
Public Sub Remove(ByVal vIndexOrInstanceUID As Variant)
    
    On Error GoTo ErrH:

    With Item(vIndexOrInstanceUID)
        Set .Parent = Nothing
        Set .ParentMap = Nothing        'also nulls MapIDsHandler ; Clear does both, Remove did only the first
    End With
    ciSectorsGroups.Remove vIndexOrInstanceUID
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxSectorsGroups.Remove", Err.Description, Erl
    
End Sub

'----------------------------------------------------------
'-- Purpose       : Unparents every group and resets the collection
'-- Prerequisites : none
'-- Invoked       : Me>ModifyGroups ; mxMap>ReleaseMap
'-- Args          : none
'----------------------------------------------------------
Public Sub Clear()

    On Error GoTo ErrH:

Dim mxSctGrp As mxSectorsGroup
    
    For Each mxSctGrp In ciSectorsGroups
        Set mxSctGrp.Members = New Collection
        Set mxSctGrp.Parent = Nothing
        Set mxSctGrp.ParentMap = Nothing
    Next
    Set ciSectorsGroups = New Collection
    
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxSectorsGroups.Clear", Err.Description, Erl
    
End Sub

'----------------------------------------------------------
'-- Purpose       : Re-registers a group under a new ID, carrying over all its properties
'                   and members
'-- Prerequisites : sOldGroupID exists in the collection
'-- Invoked       : Me>ModifyGroups, >ApplyGroupsAssignment
'-- Args          : sOldGroupID = current ID ; sNewGroupID = target ID
'----------------------------------------------------------
Public Sub Rename(ByVal sOldGroupID As String, ByVal sNewGroupID As String)

    On Error GoTo ErrH:

Dim cMembers      As Collection
Dim sLongLabel    As String, sShortLabel  As String, sDefaultLongLabel As String
Dim sLabelI18nKey As String
Dim sPseudoShpId  As String
Dim lHeight       As Long, lWidth As Long
Dim lLeft         As Long, lTop As Long
Dim eStore        As peI18N_TMODES_STORES
    
    lHeight = Me(sOldGroupID).Height
    lLeft = Me(sOldGroupID).Left
    sLongLabel = Me(sOldGroupID).LongLabel
    Set cMembers = New Collection
    Set cMembers = Me(sOldGroupID).Members
    sPseudoShpId = Me(sOldGroupID).PseudoDShpId
    sShortLabel = Me(sOldGroupID).GetLabel(peFCT_UFFRMT_LBLSETG_SHORTLBL)
    lTop = Me(sOldGroupID).top
    lWidth = Me(sOldGroupID).Width
    eStore = Me(sOldGroupID).LabelStore
    sDefaultLongLabel = Me(sOldGroupID).DefaultLongLabel
    sLabelI18nKey = Me(sOldGroupID).LabelI18nKey

    Me.Remove sOldGroupID

    Me.Add sNewGroupID
    With Me(sNewGroupID)
        .GroupID = sNewGroupID
        .Height = lHeight
        .Left = lLeft
        .LongLabel = sLongLabel
        Set .Members = cMembers
        .PseudoDShpId = sPseudoShpId
        .ShortLabel = sShortLabel
        .LabelStore = eStore
        .DefaultLongLabel = sDefaultLongLabel
        .LabelI18nKey = sLabelI18nKey
        .LongLabel = sLongLabel
        .top = lTop
        .Width = lWidth
    End With
    
    
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxSectorsGroups.Rename", Err.Description, Erl
    
End Sub

'----------------------------------------------------------
'-- Purpose       : Builds Map>SectorsGroups from the source GroupId column ; falls back to
'                   a single default group when the source declares none
'-- Prerequisites : Me>ParentMap>MapSourceSheet is loaded
'-- Invoked       : mxMap>DrawMap
'-- Args          : none
'----------------------------------------------------------
Public Sub InitStatic()

    On Error GoTo ErrH:

Dim avTmp()     As Variant
Dim avTmp2()    As Variant
Dim sSplitter   As String
Dim i           As Long
Const iGRPID    As Integer = 1
Const iGRPLABEL As Integer = 2
    
    sSplitter = ThisWorkbook.PROJECTFIELDSPLITTER
    
    avTmp = Me.ParentMap.MapSourceSheet.GetMapDataGroupsArray
    
    On Error Resume Next
    i = UBound(avTmp)
    If Err.Number <> 0 Then
        ' if 'overflow' error is raised, means there is no group defined on map source
        ' as i is an integer and GroupId column is empty
        ' In that case, the default unique group is created
        Me.Add Me.MapIDsHandler.GetIDDefaultGroupID
        With Me.Item(Me.MapIDsHandler.GetIDDefaultGroupID)
            .GroupID = .InstanceUID
            .LongLabel = GetText("PJT_SECTGRPS_OBJ_LBEL_DEFAULTGROUP", Me.ParentMap.Language)
            .ShortLabel = GetText("PJT_SECTGRPS_OBJ_LBEL_DEFAULTGROUP", Me.ParentMap.Language)
            .PseudoDShpId = Me.MapIDsHandler.MakeGroupPseudoShapeID(.GroupID)
            
            .LabelStore = peI18N_TMODES_STORE_ADDINSTRARRAY
            .LabelI18nKey = "PJT_SECTGRPS_OBJ_LBEL_DEFAULTGROUP"
            
        End With
        Me.ParentMap.AreGroupsDefined = True
        Me.ParentMap.GroupsCount = 1
        Exit Sub
    End If
    Err.Clear: On Error GoTo ErrH:
    
    For i = LBound(avTmp) To UBound(avTmp)
        ReDim Preserve avTmp2(1 To i)
        avTmp2(i) = avTmp(i, iGRPID) & sSplitter & avTmp(i, iGRPLABEL)
    Next i
    avTmp2 = fmodArraysFunctions.DeleteDuplicates1Col(avTmp2)
                
    For i = LBound(avTmp2) To UBound(avTmp2)
        ' To avoid background shapes to be defined as group
        If Not Me.MapIDsHandler.HasIDABackgroundGroupID(Split(avTmp2(i), sSplitter)(0)) Then
            Me.Add Split(avTmp2(i), sSplitter)(iGRPID - 1)
            With Me.Item(Split(avTmp2(i), sSplitter)(iGRPID - 1))
                .GroupID = .InstanceUID
                .LongLabel = Split(avTmp2(i), sSplitter)(iGRPLABEL - 1)
                .ShortLabel = Split(avTmp2(i), sSplitter)(iGRPLABEL - 1)
                .PseudoDShpId = Me.MapIDsHandler.MakeGroupPseudoShapeID(.GroupID)
                
                .LabelStore = peI18N_TMODES_STORE_MAPTRANSMATRIX
                .DefaultLongLabel = .LongLabel
                .DefaultShortLabel = .ShortLabel
                .TranslationSheetCodeName = Me.ParentMap.MapSourceSheet.MapTranslationSheetCodeName
                
            End With
        End If
    Next i
    
    Me.ParentMap.AreGroupsDefined = True
    Me.ParentMap.GroupsCount = i - 1
        
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxSectorsGroups.InitStatic", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Builds Map>SectorsGroups from a GroupsList sheet : the user-selected
'                   group plus the default out-of-group
'-- Prerequisites : Me>ParentMap>Parent>MapsGroupsListSheet holds the list
'-- Invoked       : mxMap>DrawMap
'-- Args          : sGrpListShtName = groups list sheet name ;
'                   sSelectedGroupID = the group picked in the wizard ; the "no group" sentinel, and the selected group in TAGS mode
'----------------------------------------------------------
Public Sub InitDynamic( _
    ByVal sGrpListShtName As String, _
    ByVal sSelectedGroupID As String)

    On Error GoTo ErrH:

Dim mxSct               As mxSector
Dim dctGroupBySourceID  As gpcDictionary
Dim dctPresent          As gpcDictionary
Dim avTmp()             As Variant
Dim vKey                As Variant
Dim sPaddedGroupID      As String, sTransCode As String
Dim bSomeOutOfGroup     As Boolean
Dim i                   As Long


'---- No group selected
    If sSelectedGroupID = Me.MapIDsHandler.GetIDDefaultGroupID Then
                
        Me.Add sSelectedGroupID
        With Me.Item(sSelectedGroupID)
            .GroupID = .InstanceUID
            .LongLabel = GetText("PJT_SECTGRPS_OBJ_LBEL_OUTOFGROUP", Me.ParentMap.Language)
            .ShortLabel = GetText("PJT_SECTGRPS_OBJ_LBEL_OUTOFGROUP", Me.ParentMap.Language)
            .PseudoDShpId = Me.MapIDsHandler.MakeGroupPseudoShapeID(.GroupID)
            
            .LabelStore = peI18N_TMODES_STORE_ADDINSTRARRAY
            .LabelI18nKey = "PJT_SECTGRPS_OBJ_LBEL_OUTOFGROUP"

        End With
        
        Me.ParentMap.AreGroupsDefined = True

    Else
            
        avTmp = Me.ParentMap.Parent.MapsGroupsListSheet.GetGroupsList(sGrpListShtName)
        avTmp = fmodArraysFunctions.DeleteDuplicatesNCol(avTmp)

    '---- Which groups the map actually carries : the membership authority answers which group
    '     each sector belongs to, so the collection is built from the values it returns. In TAGS
    '     mode that set holds the single selected group.
        ' The list and the group come from the arguments : at drawing time ParentMap>MapSourceSheet
        ' is the map's own instance and carries neither (the wizard's does)
        Set dctGroupBySourceID = Me.ParentMap.MapSourceSheet.GetNewMapGroupsBySourceID( _
                                    sGrpListShtName, sSelectedGroupID, bSomeOutOfGroup)
        Set dctPresent = New gpcDictionary
        For Each vKey In dctGroupBySourceID.Keys
            If Not dctPresent.Exists(dctGroupBySourceID(vKey)) Then _
                dctPresent(dctGroupBySourceID(vKey)) = vbNullString
        Next

    '---- One group per present GroupID, its labels read from the list
        sTransCode = ThisWorkbook.Maps.MapsGroupsListSheet.GroupsListTranslationSheetCodeName(sGrpListShtName)
        For i = LBound(avTmp, 1) To UBound(avTmp, 1)
            sPaddedGroupID = Me.MapIDsHandler.PadGroupID(CStr(avTmp(i, peFCT_GLISTS_COLINDX_SOURCEID)))
            If dctPresent.Exists(sPaddedGroupID) Then
                Me.Add sPaddedGroupID
                With Me.Item(sPaddedGroupID)
                    .GroupID = .InstanceUID
                    .LongLabel = avTmp(i, peFCT_GLISTS_COLINDX_LONGLABEL)
                    .ShortLabel = avTmp(i, peFCT_GLISTS_COLINDX_SHORTLABEL)
                    .PseudoDShpId = Me.MapIDsHandler.MakeGroupPseudoShapeID(.GroupID)
                    .LabelStore = peI18N_TMODES_STORE_MAPTRANSMATRIX
                    .DefaultLongLabel = .LongLabel
                    .DefaultShortLabel = .ShortLabel
                    .TranslationSheetCodeName = sTransCode
                End With
            End If
        Next i

    '---- The out-of-group bucket, only when a sector falls outside : in TAGS mode that is the
    '     rest of the map, in PARTITION mode it may be nobody - and an empty group would then
    '     pollute the tree, the coloring and the legend
        If bSomeOutOfGroup Then
            Me.Add Me.MapIDsHandler.GetIDDefaultGroupID
            With Me.Item(Me.MapIDsHandler.GetIDDefaultGroupID)
                .GroupID = .InstanceUID
                .LongLabel = GetText("PJT_SECTGRPS_OBJ_LBEL_OUTOFGROUP", Me.ParentMap.Language)
                .ShortLabel = .LongLabel
                .PseudoDShpId = Me.MapIDsHandler.MakeGroupPseudoShapeID(.GroupID)
                .LabelStore = peI18N_TMODES_STORE_ADDINSTRARRAY
                .LabelI18nKey = "PJT_SECTGRPS_OBJ_LBEL_OUTOFGROUP"
            End With
        End If

        Me.ParentMap.AreGroupsDefined = True
        Me.ParentMap.GroupsCount = Me.Count

    End If

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxSectorsGroups.InitDynamic", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Persists each group's labels and pseudo-shape ID to the backup sheet,
'                   storing native or user labels per LabelStore
'-- Prerequisites : Me is populated ; Me>Parent>MapBackupSheet resolves
'-- Invoked       : Me>FinishGroupsModification ; mxMap>DrawMap
'-- Args          : none
'----------------------------------------------------------
Public Sub SaveToSheet()

    On Error GoTo ErrH:

Dim mxSctGrp    As mxSectorsGroup
Dim gpcTbl      As gpcTable
Dim avTmp()
Dim i           As Long
     
    avTmp = Array("LongLabel", "ShortLabel", "PseudoDShpId", "LabelStore") 'N.B:table constants, in the order of ceTBL_LSKEYS_SCTSGRPS_BACKUP
    '-- The table read at load is the one rewritten : it knows the block it read, which gpcTable>ToSheet
    '   clears before writing. A new table would leave the last rows of a longer block on the sheet
    If coBackupTable Is Nothing Then Set coBackupTable = New gpcTable Else coBackupTable.Clear
    Set gpcTbl = coBackupTable
    
    With gpcTbl
    
    For i = LBound(avTmp) To UBound(avTmp): .AddNewList avTmp(i): Next
    
    For Each mxSctGrp In ciSectorsGroups
        Select Case mxSctGrp.LabelStore
            Case peI18N_TMODES_STORE_MAPTRANSMATRIX
                .AddToList ceLONGLABEL, mxSctGrp.GroupID, mxSctGrp.DefaultLongLabel     'native long label
                .AddToList ceSHORTLABEL, mxSctGrp.GroupID, mxSctGrp.DefaultShortLabel   'native short label
            Case peI18N_TMODES_STORE_USERTYPED
                .AddToList ceLONGLABEL, mxSctGrp.GroupID, mxSctGrp.LongLabel            'user value
                .AddToList ceSHORTLABEL, mxSctGrp.GroupID, mxSctGrp.ShortLabel
            Case Else 'interface store : re-derived at load
                .AddToList ceLONGLABEL, mxSctGrp.GroupID, vbNullString
                .AddToList ceSHORTLABEL, mxSctGrp.GroupID, vbNullString
        End Select
        .AddToList cePSEUDODSHPID, mxSctGrp.GroupID, mxSctGrp.PseudoDShpId
        .AddToList ceLABELSTORE, mxSctGrp.GroupID, CLng(mxSctGrp.LabelStore)
    Next
    Me.ParentMap.MapBackupSheet.SaveTableSectorsGroups gpcTbl
    
    End With
                
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxSectorsGroups.SaveToSheet", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Rebuilds groups from the backup sheet : labels, dimensions, calc
'                   settings and members, re-deriving each label source
'-- Prerequisites : a backup exists ; Me>Parent>MapBackupSheet resolves
'-- Invoked       : mxMaps>LoadMap
'-- Args          : none
'----------------------------------------------------------
Public Sub Load()

    On Error GoTo ErrH:

Dim gpcTbl   As gpcTable
Dim v        As Variant
Dim iGrpsCnt As Integer
    
    Set gpcTbl = Me.ParentMap.MapBackupSheet.LoadTableSectorsGroups
    Set coBackupTable = gpcTbl          'kept : the next save rewrites this very table, and so clears its block
    
'---- Loads group properties except group dimensions
    For Each v In gpcTbl.RowsHeaders
        Me.Add v
        With Me.Item(v)
            .GroupID = .InstanceUID
            .PseudoDShpId = gpcTbl(cePSEUDODSHPID, v)
        '-- the label source, as Me>SaveToSheet wrote it : a GroupID says nothing of its label
            If Not IsNumeric(gpcTbl(ceLABELSTORE, v)) Then _
                Err.Raise peERR_ERRHDL_CODENBR_UNEXPECTEDACTION, "mxSectorsGroups.Load", _
                          "No label source saved for the group " & v & " : the map was drawn before it was saved."
            .LabelStore = CLng(gpcTbl(ceLABELSTORE, v))
        '-- sets label depending on label source
            Select Case .LabelStore
                Case peI18N_TMODES_STORE_ADDINSTRARRAY
                    .LabelI18nKey = IIf(Me.ParentMap.AreGroupsStatic, _
                        "PJT_SECTGRPS_OBJ_LBEL_DEFAULTGROUP", "PJT_SECTGRPS_OBJ_LBEL_OUTOFGROUP")
                Case peI18N_TMODES_STORE_USERTYPED
                    .LongLabel = gpcTbl(ceLONGLABEL, v)          'user value
                    .ShortLabel = gpcTbl(ceSHORTLABEL, v)
                Case Else  'MAPSOURCE
                    .DefaultLongLabel = gpcTbl(ceLONGLABEL, v)   'default long label from map source or user's groupslist choice
                    .DefaultShortLabel = gpcTbl(ceSHORTLABEL, v) 'default short label from map source or user's groupslist choice
                    '-- static groups -> source MapT ; dynamic groups (from a GroupsList) -> its GrpT (mirrors InitStatic / InitDynamic)
                    If Me.ParentMap.AreGroupsStatic Then
                        .TranslationSheetCodeName = Me.ParentMap.MapSourceSheet.MapTranslationSheetCodeName
                    Else
                        .TranslationSheetCodeName = ThisWorkbook.Maps.MapsGroupsListSheet.GroupsListTranslationSheetCodeName(Me.ParentMap.GrpsLstSheetCodeName)
                    End If
            End Select
        End With
        iGrpsCnt = iGrpsCnt + 1
    Next
    
'----Sets groups count
    Me.ParentMap.GroupsCount = iGrpsCnt

'---- Loads groups dimensions
    LoadGroupsDimensions

'---- Loads groups calculation Settings
    If Me.ParentMap.MapBackupSheet.UfDataChoiceSaved > 0 Then LoadCalcSettings

'---- Sets groups members
    SetGroupsMembers

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxSectorsGroups.Load", Err.Description, Erl
    
End Sub

'----------------------------------------------------------
'-- Purpose       : Assigns each sector to the group it belongs to (fills group Members)
'-- Prerequisites : existing sectors
'-- Invoked       : Me>Load, >ModifyGroups, >ApplyGroupsAssignment ; mxMap>DrawMap
'-- Args          : none
'----------------------------------------------------------
Public Sub SetGroupsMembers()

    On Error GoTo ErrH:

Dim mxSctGrp As mxSectorsGroup
Dim mxSct    As mxSector
Dim sID      As String

    If Me.Count = 0 Then
        GoTo ExitSub:
    End If

    For Each mxSctGrp In ciSectorsGroups
        For Each mxSct In Me.ParentMap.Sectors
            sID = vbNullString
            On Error Resume Next
            sID = mxSctGrp.Members(mxSct.ParentedID)
            On Error GoTo ErrH:
            If sID = vbNullString Then
                If mxSct.GroupID = mxSctGrp.GroupID Then _
                    mxSctGrp.Members.Add mxSct.ParentedID, mxSct.ParentedID
            End If
        Next
    Next

ExitSub:
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxSectorsGroups.SetGroupsMembers", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Sizes every group then persists the resulting dimensions
'-- Prerequisites : existing groups
'-- Invoked       : Me>FinishGroupsModification ; mxMap>DrawMap, >InitDShpTypesDataDShapes,
'                   >UpdateDTypesAndDShapes
'-- Args          : none
'----------------------------------------------------------
Public Sub SetGroupsDimensions()

    On Error GoTo ErrH:

Dim dctShapesByGroup    As gpcDictionary
Dim mxSctGrp            As mxSectorsGroup
Dim mxSctShp            As mxSectorShape
Dim bMapWasGrouped      As Boolean

'---- Distributes the sector shapes by group
    Set dctShapesByGroup = New gpcDictionary
    For Each mxSctShp In Me.ParentMap.SectorShapes
        If Not dctShapesByGroup.Exists(mxSctShp.GroupID) Then _
            dctShapesByGroup.Add mxSctShp.GroupID, New Collection
        dctShapesByGroup.Item(mxSctShp.GroupID).Add mxSctShp
    Next

'---- One ungroup / regroup cycle for the whole batch : the children's shape references
'     must be reachable while the boxes are read
    bMapWasGrouped = Me.ParentMap.Grouped
    If bMapWasGrouped Then Me.ParentMap.MapFormatter.UnGroupShapes

    For Each mxSctGrp In ciSectorsGroups
        If dctShapesByGroup.Exists(mxSctGrp.GroupID) Then _
            mxSctGrp.SetGroupDimensions dctShapesByGroup.Item(mxSctGrp.GroupID)
    Next

    If bMapWasGrouped Then Me.ParentMap.MapFormatter.GroupShapes
    
    SaveGroupsDimensionsToSheet
    
    Exit Sub
    
ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxSectorsGroups.SetGroupsDimensions", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Persists group dimensions to the backup sheet (only when dimensions are set)
'-- Prerequisites : existing groups dimensions
'-- Invoked       : Me>FollowMapGeometry, >SetGroupsDimensions
'-- Args          : none
'----------------------------------------------------------
Private Sub SaveGroupsDimensionsToSheet()

    On Error GoTo ErrH:

    Me.ParentMap.MapBackupSheet.SaveArrayGroupsDimensions Me
    
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxSectorsGroups.SaveGroupsDimensionsToSheet", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Restores group dimensions (top, left, height, width) from the backup sheet
'-- Prerequisites : saved groups dimensions on the backup sheet
'-- Invoked       : Me>Load
'-- Args          : none
'----------------------------------------------------------
Private Sub LoadGroupsDimensions()

    On Error GoTo ErrH:

Dim avGrpDim()  As Variant
Dim asDim()     As String
Dim sGrpID      As String
Dim i           As Long
Const iTOP      As Integer = 0
Const iLEFT     As Integer = 1
Const iHEIGHT   As Integer = 2
Const iWIDTH    As Integer = 3

    avGrpDim = Me.ParentMap.MapBackupSheet.LoadArrayGroupsDimensionsArray

    If Not fmodArraysFunctions.IsArrayEmpty(avGrpDim) Then
        For i = LBound(avGrpDim, 1) To UBound(avGrpDim, 1)
            sGrpID = avGrpDim(i, LBound(avGrpDim, 2)) 'N.B: GroupID = first column of array
            
            asDim = Split(avGrpDim(i, UBound(avGrpDim, 2)), ThisWorkbook.PROJECTSTRINGSPLITTER) 'N.B: GroupDimensions = last column of array
            If UBound(asDim) >= iWIDTH Then
            With Me.Item(sGrpID)
                .top = asDim(iTOP)
                .Left = asDim(iLEFT)
                .Height = asDim(iHEIGHT)
                .Width = asDim(iWIDTH)
            End With
            End If
        Next i
    End If
    
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxSectorsGroups.LoadGroupsDimensions", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Follows a move or a resize of the whole grouped map : every group box is carried
'                   by the same translation and scaling as the map group, then saved
'-- Prerequisites : group boxes measured on the map before the change (Me>SetGroupsDimensions)
'-- Invoked       : mxMapShapes>FollowMapGroupBoxes
'-- Args          : dblOldTop, dblOldLeft, dblOldWidth, dblOldHeight - the map group before the change ;
'                   dblNewTop, dblNewLeft, dblNewWidth, dblNewHeight - after it
'-- N.B           : arithmetic only : inside the group the sector shapes cannot be read without ungrouping
'----------------------------------------------------------
Public Sub FollowMapGeometry( _
    ByVal dblOldTop As Double, ByVal dblOldLeft As Double, _
    ByVal dblOldWidth As Double, ByVal dblOldHeight As Double, _
    ByVal dblNewTop As Double, ByVal dblNewLeft As Double, _
    ByVal dblNewWidth As Double, ByVal dblNewHeight As Double)

    On Error GoTo ErrH:

Dim mxSctGrp    As mxSectorsGroup
Dim dblScaleX   As Double, dblScaleY As Double

    If dblOldWidth <= 0 Or dblOldHeight <= 0 Then _
        Err.Raise peERR_ERRHDL_CODENBR_UNEXPECTEDACTION, Err.Source, "Map group with no size"
    dblScaleX = dblNewWidth / dblOldWidth
    dblScaleY = dblNewHeight / dblOldHeight

    For Each mxSctGrp In ciSectorsGroups
        With mxSctGrp
            .Left = dblNewLeft + (.Left - dblOldLeft) * dblScaleX
            .top = dblNewTop + (.top - dblOldTop) * dblScaleY
            .Width = .Width * dblScaleX
            .Height = .Height * dblScaleY
        End With
    Next

    SaveGroupsDimensionsToSheet

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxSectorsGroups.FollowMapGeometry", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Puts the calculation settings in line with the map's tokens : a token still there keeps
'                   its mode, level and weight ; a new token takes those of its type ; a token gone loses
'                   its row
'-- Prerequisites : the DataShapeTypes and their tokens are those of the map
'-- Invoked       : mxData>InitDataTable ; mxDataShapes>ModifyDataShapesChartType
'-- Args          : none
'-- N.B           : called at every data update : the settings are kept, or every group calculation would
'                   silently go back to the average
'-- N.B           : a new token takes the settings of the first calculated token of its type that is
'                   already there : GrpCalc sets a type's tokens together, and its lists and legends speak
'                   for the whole type. Without such a token, it gets the average of level 1, without
'                   weight
'-- N.B           : a weighted average turns plain when its weight token is gone, or reads a data of its
'                   own type, which the form could not show. A data choice re-points the weights first, by
'                   their column (Me>RepointWeights)
'-- N.B           : the same table is emptied, never replaced : it knows the backup block that
'                   gpcTable>ToSheet clears at the next save
'----------------------------------------------------------
Public Sub SyncCalcSettings()

    On Error GoTo ErrH:

Dim mxDShpType      As mxDataShapeType
Dim mxDShpTypeToken As mxDataShapeTypeToken
Dim mxWeightToken   As mxDataShapeTypeToken
Dim dctFormer       As gpcDictionary            'token -> Array(mode, level, weight token)
Dim dctOwnColumns   As gpcDictionary            'the data columns the type's calculated tokens read
Dim avFormer        As Variant
Dim avTypeFormer    As Variant                  'the settings a new token of the type takes, Empty if none
Dim vKey            As Variant
Dim avTmp()
Dim sDToken         As String
Dim bWeightLost     As Boolean
Dim i               As Long

'---- The current settings, row by row
    Set dctFormer = New gpcDictionary
    If Me.CalcSettings Is Nothing Then
        Set Me.CalcSettings = New gpcTable
    ElseIf Me.CalcSettings.Count > 0 Then
        For Each vKey In Me.CalcSettings.RowsHeaders.Keys
            dctFormer.Add CStr(vKey), Array(Me.CalcSettings(ceCALCMODE, vKey), _
                                            Me.CalcSettings(ceCALCLEVEL, vKey), _
                                            Me.CalcSettings(ceCALCWEIGHTTOKEN, vKey))
        Next vKey
    End If

'---- The table again, one row per token of the map
    avTmp = Array("CalcMode", "CalcLevel", "CalcWeightToken") 'N.B: see enum ceRNG_BACKUP_COL in mxMapBackupSheet for the order of columns in that array
    Me.CalcSettings.Clear
    For i = LBound(avTmp) To UBound(avTmp)
        Me.CalcSettings.AddNewList avTmp(i)
    Next i

    For Each mxDShpType In Me.ParentMap.DataShapeTypes

    '-- the type's own data columns, and its settings : those of its first calculated token already there
        Set dctOwnColumns = New gpcDictionary
        avTypeFormer = Empty
        For Each mxDShpTypeToken In mxDShpType.Tokens
            If mxDShpTypeToken.IsUsedForCalculations Then
                dctOwnColumns(CStr(mxDShpTypeToken.DataColumnIndexInSource)) = True
                If IsEmpty(avTypeFormer) And dctFormer.Exists(mxDShpTypeToken.TokenID) Then _
                    avTypeFormer = dctFormer(mxDShpTypeToken.TokenID)
            End If
        Next mxDShpTypeToken

        For Each mxDShpTypeToken In mxDShpType.Tokens
            sDToken = mxDShpTypeToken.TokenID
            If Not Me.MapIDsHandler.IsType(mxDShpTypeToken.TypeID, peSector, peLabel) Then
                If dctFormer.Exists(sDToken) Then
                    avFormer = dctFormer(sDToken)
                Else
                    avFormer = avTypeFormer
                End If
                If IsEmpty(avFormer) Then
                    Me.SetCalcMode sDToken, peFCT_UFFRMT_GRPCALCN_AVERAGE
                    Me.SetCalcLevel sDToken, Me.MapIDsHandler.SetIDLevelID(peLevel1)
                    Me.SetCalcWeightToken sDToken, vbNullString
                Else
                    Me.SetCalcMode sDToken, avFormer(LBound(avFormer))
                    Me.SetCalcLevel sDToken, avFormer(LBound(avFormer) + 1)
                    Me.SetCalcWeightToken sDToken, CStr(avFormer(LBound(avFormer) + 2))
                    '-- a weight token gone, or reading a data of the type : the weighted average turns plain
                    If CLng(avFormer(LBound(avFormer))) = peFCT_UFFRMT_GRPCALCN_WEIGHTEDAVERAGE Then
                        Set mxWeightToken = Me.ParentMap.DataShapeTypes.GetTokenFromTokenID(CStr(avFormer(LBound(avFormer) + 2)))
                        bWeightLost = (mxWeightToken Is Nothing)
                        If Not bWeightLost Then bWeightLost = dctOwnColumns.Exists(CStr(mxWeightToken.DataColumnIndexInSource))
                        If bWeightLost Then
                            Me.SetCalcMode sDToken, peFCT_UFFRMT_GRPCALCN_AVERAGE
                            Me.SetCalcWeightToken sDToken, vbNullString
                        End If
                    End If
                End If
            End If
        Next mxDShpTypeToken
    Next mxDShpType

    Me.SaveCalcSettings

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxSectorsGroups.SyncCalcSettings", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : The data column of each weight in use : for every weighted average, its token -> the
'                   column its weight token reads
'-- Prerequisites : Me>CalcSettings is loaded ; the DataShapeTypes are still those the weights name
'-- Invoked       : mxMap>UpdateDTypesAndDShapes ; ufDataChoice>IsAnyGroupWeightLost
'-- Args          : none
'-- Returns       : the dictionary, empty when no weighted average is set
'-- N.B           : read before a data choice rebuilds the tokens : a token ID may then read another column,
'                   the column is what the user chose
'----------------------------------------------------------
Public Function WeightColumns() As gpcDictionary

    On Error GoTo ErrH:

Dim mxTkn           As mxDataShapeTypeToken
Dim vKey            As Variant
Dim sWeightTokenID  As String

    Set WeightColumns = New gpcDictionary
    If Me.CalcSettings Is Nothing Then Exit Function
    If Me.CalcSettings.Count = 0 Then Exit Function

    For Each vKey In Me.CalcSettings.RowsHeaders.Keys
        If CLng(Me.GetCalcMode(CStr(vKey))) = peFCT_UFFRMT_GRPCALCN_WEIGHTEDAVERAGE Then
            sWeightTokenID = Me.GetCalcWeightToken(CStr(vKey))
            Set mxTkn = Me.ParentMap.DataShapeTypes.GetTokenFromTokenID(sWeightTokenID)
            If mxTkn Is Nothing Then _
                Err.Raise peERR_ERRHDL_CODENBR_UNEXPECTEDACTION, "mxSectorsGroups.WeightColumns", _
                          "The weight token " & sWeightTokenID & " of " & CStr(vKey) & " is not on the map"
            WeightColumns.Add CStr(vKey), CLng(mxTkn.DataColumnIndexInSource)
        End If
    Next vKey

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxSectorsGroups.WeightColumns", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Once a data choice has rebuilt the tokens, each weight follows its data column : it
'                   names the token that now reads that column, or its average turns plain when none does
'-- Prerequisites : the DataShapeTypes are rebuilt ; dctWeightColumns was read before (Me>WeightColumns)
'-- Invoked       : mxMap>UpdateDTypesAndDShapes
'-- Args          : dctWeightColumns - each weighted token -> the column of its weight, before the rebuild
'-- N.B           : the rows of the tokens gone are still there : Me>SyncCalcSettings drops them next
'----------------------------------------------------------
Public Sub RepointWeights(ByVal dctWeightColumns As gpcDictionary)

    On Error GoTo ErrH:

Dim vKey            As Variant
Dim sWeightTokenID  As String

    For Each vKey In dctWeightColumns.Keys
        sWeightTokenID = Me.ParentMap.DataShapeTypes.GetTokenIDFromDataColumn(CLng(dctWeightColumns(vKey)))
        If Len(sWeightTokenID) = 0 Then
            Me.SetCalcMode CStr(vKey), peFCT_UFFRMT_GRPCALCN_AVERAGE
            Me.SetCalcWeightToken CStr(vKey), vbNullString
        Else
            Me.SetCalcWeightToken CStr(vKey), sWeightTokenID
        End If
    Next vKey

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxSectorsGroups.RepointWeights", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Persists the groups calculation settings table to the backup sheet
'-- Prerequisites : existing calculation settings
'-- Invoked       : Me>SyncCalcSettings ; mxUfCtrlEventsHFormatting2>GrpCalc
'-- Args          : none
'----------------------------------------------------------
Public Sub SaveCalcSettings()

    On Error GoTo ErrH:

    Me.ParentMap.MapBackupSheet.SaveTableGrpCalcSettings

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxSectorsGroups.SaveCalcSettings", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Restores the groups calculation settings table from the backup sheet
'-- Prerequisites : saved calculation settings on the backup sheet
'-- Invoked       : Me>Load, >ModifyGroups
'-- Args          : none
'----------------------------------------------------------
Public Sub LoadCalcSettings()

    On Error GoTo ErrH:

    If Me.CalcSettings Is Nothing Then Set Me.CalcSettings = New gpcTable
    Me.ParentMap.MapBackupSheet.LoadTableGrpCalcSettings Me.CalcSettings

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxSectorsGroups.LoadCalcSettings", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Sets the calculation mode (peFCT_UFFRMT_GRPCALCN_OPTIONS) for one token
'-- Prerequisites : Me>CalcSettings is loaded
'-- Invoked       : Me>SyncCalcSettings, >RepointWeights ; mxUfCtrlEventsHFormatting2>GrpCalc
'-- Args          : sDShpTypeTokenID = token ID ; vCalcMode = mode value
'----------------------------------------------------------
Public Sub SetCalcMode(ByVal sDShpTypeTokenID As String, ByVal vCalcMode As Variant)

    On Error GoTo ErrH:

    Me.CalcSettings(ceCALCMODE, sDShpTypeTokenID) = vCalcMode

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxSectorsGroups.SetCalcMode", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Reads the calculation mode for one token
'-- Prerequisites : Me>CalcSettings is loaded
'-- Invoked       : mxLegendShapes>GroupCalcCaption ; mxSectorsGroup>CalculateValue ;
'                   mxUfCtrlEventsHFormatting2>GrpCalc, >SyncGroupCalcCombos
'-- Args          : sDShpTypeTokenID = token ID
'-- Returns       : the calc mode value
'----------------------------------------------------------
Public Function GetCalcMode(ByVal sDShpTypeTokenID As String) As Variant

    On Error GoTo ErrH:

    GetCalcMode = Me.CalcSettings(ceCALCMODE, sDShpTypeTokenID)

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxSectorsGroups.GetCalcMode", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Sets the calculation level for one token
'-- Prerequisites : Me>CalcSettings is loaded
'-- Invoked       : Me>SyncCalcSettings ; mxUfCtrlEventsHFormatting2>GrpCalc
'-- Args          : sDShpTypeTokenID = token ID ; vValue = level value
'----------------------------------------------------------
Public Sub SetCalcLevel(ByVal sDShpTypeTokenID As String, ByVal vValue As Variant)

    On Error GoTo ErrH:

    Me.CalcSettings(ceCALCLEVEL, sDShpTypeTokenID) = CStr(vValue)

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxSectorsGroups.SetCalcLevel", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Reads the calculation level for one token
'-- Prerequisites : Me>CalcSettings is loaded
'-- Invoked       : mxLegendShapes>GroupCalcCaption ; mxSectorsGroup>CalculateValue ;
'                   mxUfCtrlEventsHFormatting2>SyncGroupCalcCombos
'-- Args          : sDShpTypeTokenID = token ID
'-- Returns       : the calc level value
'----------------------------------------------------------
Public Function GetCalcLevel(ByVal sDShpTypeTokenID As String) As String

    On Error GoTo ErrH:

    GetCalcLevel = Me.CalcSettings(ceCALCLEVEL, sDShpTypeTokenID)

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxSectorsGroups.GetCalcLevel", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Sets the weight token of one token's weighted average
'-- Prerequisites : Me>CalcSettings is loaded
'-- Invoked       : Me>SyncCalcSettings, >RepointWeights ; mxUfCtrlEventsHFormatting2>GrpCalc
'-- Args          : sDShpTypeTokenID = token ID ; sWeightTokenID = the token whose values weigh, "" for none
'----------------------------------------------------------
Public Sub SetCalcWeightToken(ByVal sDShpTypeTokenID As String, ByVal sWeightTokenID As String)

    On Error GoTo ErrH:

    Me.CalcSettings(ceCALCWEIGHTTOKEN, sDShpTypeTokenID) = sWeightTokenID

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxSectorsGroups.SetCalcWeightToken", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Reads the weight token of one token's weighted average
'-- Prerequisites : Me>CalcSettings is loaded
'-- Invoked       : Me>WeightColumns ; mxSectorsGroup>CalculateValue ; mxLegendShapes>GroupCalcCaption ;
'                   mxUfCtrlEventsHFormatting2>SyncGroupCalcCombos
'-- Args          : sDShpTypeTokenID = token ID
'-- Returns       : the weight token ; "" when none
'----------------------------------------------------------
Public Function GetCalcWeightToken(ByVal sDShpTypeTokenID As String) As String

    On Error GoTo ErrH:

    GetCalcWeightToken = CStr(Me.CalcSettings(ceCALCWEIGHTTOKEN, sDShpTypeTokenID))

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxSectorsGroups.GetCalcWeightToken", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Recomputes every group value for all tokens, according to Me>CalcSettings
'-- Prerequisites : existing DataShapeType objects and groups in the collection
'-- Invoked       : Me>FinishGroupsModification ; mxData>InitDataTable ; mxDataShapes>ModifyDataShapesChartType ; mxMaps>LoadMap
'-- Args          : none
'----------------------------------------------------------
Public Sub CalculateAllValues()

    On Error GoTo ErrH:

Dim mxSctGrp        As mxSectorsGroup
Dim mxDShpType      As mxDataShapeType
Dim mxDShpTypeToken As mxDataShapeTypeToken

    EraseGroupsKeysFromData

    For Each mxDShpType In Me.ParentMap.DataShapeTypes
        For Each mxDShpTypeToken In mxDShpType.Tokens
            If mxDShpTypeToken.IsUsedForCalculations Then
                For Each mxSctGrp In ciSectorsGroups
                    mxSctGrp.CalculateValue mxDShpTypeToken.TokenID
                Next
            End If
        Next
    Next
        
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxSectorsGroups.CalculateAllValues", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Recomputes group values for the token passed, according to Me>CalcSettings
'-- Prerequisites : existing group in the collection
'-- Invoked       : Me>RecalculateGroupValuesOfType
'-- Args          : sDShpTypeTokenID = token ID
'----------------------------------------------------------
Public Sub CalculateValuesForDShpType(ByVal sDShpTypeTokenID As String)

    On Error GoTo ErrH:

Dim mxSctGrp As mxSectorsGroup

    EraseGroupsKeysFromData sDShpTypeTokenID

    For Each mxSctGrp In ciSectorsGroups
        mxSctGrp.CalculateValue sDShpTypeTokenID
    Next

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxSectorsGroups.CalculateValuesForDShpType", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Recomputes the group values of one data shape type with its calc settings, then
'                   shows them on the drawn map : only what the groups change is repainted
'-- Prerequisites : Me>CalcSettings holds the type's settings ; the map is drawn
'-- Invoked       : mxUfCtrlEventsHFormatting2>GrpCalc
'-- Args          : sDShpTypeID - the type's key in Map>DataShapeTypes
'-- N.B           : sector colors : the group level is reclassified and repainted (ApplyColoring repaints
'                   the levels colored by group with it). Charts : the groups' charts are rewritten ; when
'                   the type's max moves, every bar and circle chart of the type is, so that all stay
'                   proportional - a bubble series carries the max of its type. A chart label is a text :
'                   it is written again from Map>Data
'-- N.B           : the shapes events watch is suspended while shapes are written (R1)
'----------------------------------------------------------
Public Sub RecalculateGroupValuesOfType(ByVal sDShpTypeID As String)

    On Error GoTo ErrH:

Dim mxDShpType      As mxDataShapeType
Dim mxDShpTypeToken As mxDataShapeTypeToken
Dim mxDShp          As Variant
Dim mxSrs           As mxDataSeries
Dim oXlSrs          As Series
Dim oGeoTransform   As mxGeoSheetTransform
Dim cSeriesIDs      As Collection
Dim vSeriesID       As Variant
Dim eChartType      As peOBJ_MTYPES_DSHPTYPS
Dim dPreviousMax    As Double
Dim bMaxMoved       As Boolean
Dim bSuspended      As Boolean
Dim sGroupLevel     As String
Dim iLayer          As Integer

    If Not Me.ParentMap.AreGroupsDefined Then Exit Sub
    Set mxDShpType = Me.ParentMap.DataShapeTypes(sDShpTypeID)

'---- The values ; the type's max before and after tells whether all its charts follow
    mxDShpType.CalcMaxValueForType
    dPreviousMax = mxDShpType.TokenMaxValue
    For Each mxDShpTypeToken In mxDShpType.Tokens
        If mxDShpTypeToken.IsUsedForCalculations Then Me.CalculateValuesForDShpType mxDShpTypeToken.TokenID
    Next mxDShpTypeToken
    mxDShpType.CalcMaxValueForType
    mxDShpType.CalcMinValueForType
    bMaxMoved = (mxDShpType.TokenMaxValue <> dPreviousMax)

    Me.ParentMap.MapShapes.MapShapesEventsWatch.SuspendWatching
    bSuspended = True

    With Me.ParentMap

'---- Sector colors : the group level is reclassified, then repainted
    If mxDShpType.BuiltInShapeType = .Parent.MapsChartTypes.BuiltInShapeTypeForSectorsColor Then
        iLayer = CInt(Me.MapIDsHandler.GetIDSerialNumber(mxDShpType.InstanceUID))
        sGroupLevel = Me.MapIDsHandler.SetIDLevelID(peLevel0)
        .MapColoring.ApplyDiscretization iLayer, sGroupLevel
        .MapColoring.ApplyColoring iLayer, sGroupLevel

'---- Charts and labels of the type : the groups', or every chart when the max moved
    Else
        Set oGeoTransform = New mxGeoSheetTransform
        Set oGeoTransform.Parent = Me.ParentMap
        For Each mxDShp In .DataShapes
            If .DataShapeTypes.DataShapeTypeTokenTypeIDs(mxDShp.DataShapeTypeTokenID) = sDShpTypeID Then
                If TypeName(mxDShp) = "mxDataShapeLabel" Then
                    If mxDShp.IsGroupShape And mxDShp.LabelType = peOBJ_MTYPES_LBLTYPE_STANDALONE Then _
                        mxDShp.RefreshText oGeoTransform
                Else
                    eChartType = .DataShapeTypes.GetDShapeTypeFromXlChartType(mxDShp.DataChart.Chart.ChartType)
                    If mxDShp.IsGroupShape Or (bMaxMoved And eChartType <> peOBJ_MTYPES_DSHPTYP_PIECHART) Then
                    '-- the series UIDs are read first : a formula is rewritten while its collection is walked
                        Set cSeriesIDs = New Collection
                        For Each mxSrs In mxDShp.DataChart.DataSeriesCollection
                            cSeriesIDs.Add mxSrs.InstanceUID
                        Next mxSrs
                        For Each vSeriesID In cSeriesIDs
                            mxDShp.DataChart.ModifySeriesFormula CStr(vSeriesID)
                        Next vSeriesID
                        mxDShp.DataChart.ApplyCommonScale
                    '-- a circle chart's bubbles changed size : back on its anchor
                        If eChartType = peOBJ_MTYPES_DSHPTYP_CCLCHART Then mxDShp.SetPosition oGeoTransform
                    '-- only a group's values changed : only its labels say something new
                        If mxDShp.IsGroupShape Then
                            For Each oXlSrs In mxDShp.DataChart.Chart.FullSeriesCollection
                                If oXlSrs.HasDataLabels Then mxDShp.DataChart.RefreshSeriesDataLabelsCaption oXlSrs.Name
                            Next oXlSrs
                        End If
                    End If
                End If
            End If
        Next mxDShp
    End If

'---- The attributes table : texts and raw values live there
    .MapShapes.SaveMapShapesAttributesTable

    End With

    Me.ParentMap.MapShapes.MapShapesEventsWatch.ResumeWatching

    Exit Sub

ErrH:
    '-- capture first : ResumeWatching below must not be what Err reports
    Dim lErrN As Long, sErrSrc As String, sErrDesc As String, lErrLine As Long
    lErrN = Err.Number
    sErrSrc = Err.Source
    sErrDesc = Err.Description
    lErrLine = Erl
    If bSuspended Then
        On Error Resume Next
        Me.ParentMap.MapShapes.MapShapesEventsWatch.ResumeWatching
        On Error GoTo 0
    End If
    fmodErrors_RaiseError lErrN, sErrSrc, "mxSectorsGroups.RecalculateGroupValuesOfType", sErrDesc, lErrLine

End Sub

'----------------------------------------------------------
'-- Purpose       : Removes preexisting group value from Map>Data
'-- Prerequisites : none
'-- Invoked       : Me>CalculateAllValues, >CalculateValuesForDShpType, >ModifyGroups, >ApplyGroupsAssignment
'-- Args          : optional : DataShapeTypeToken for which value must be deleted
'----------------------------------------------------------
Private Sub EraseGroupsKeysFromData(Optional ByVal sDShpTypeTokenID As String)

    On Error GoTo ErrH:

Dim mxDShpType      As mxDataShapeType
Dim mxDShpTypeToken As mxDataShapeTypeToken
Dim mxSctGrp        As mxSectorsGroup
Dim sGrpDataKey     As String

    If sDShpTypeTokenID = vbNullString Then

        For Each mxDShpType In Me.ParentMap.DataShapeTypes
            For Each mxDShpTypeToken In mxDShpType.Tokens
                If mxDShpTypeToken.IsUsedForCalculations Then
                    For Each mxSctGrp In ciSectorsGroups
                        sGrpDataKey = mxSctGrp.PseudoDShpId
                        '-- Per-list removal
                        If Me.ParentMap.Data.GetList(mxDShpTypeToken.TokenID).ContainsKey(sGrpDataKey) Then _
                            Me.ParentMap.Data.RemoveFromList mxDShpTypeToken.TokenID, sGrpDataKey
                    Next
                End If
            Next
        Next
    
    Else
    
        For Each mxSctGrp In ciSectorsGroups
            sGrpDataKey = mxSctGrp.PseudoDShpId
            If Me.ParentMap.Data.GetList(sDShpTypeTokenID).ContainsKey(sGrpDataKey) Then _
                Me.ParentMap.Data.RemoveFromList sDShpTypeTokenID, sGrpDataKey
        Next
    
    End If

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxSectorsGroups.EraseGroupsKeysFromData", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Applies the groups-modification form : detects added / relabelled /
'                   re-membered groups, renames the sector-level map objects after their new group,
'                   draws the groups' data shapes again and applies the data to the map
'-- Prerequisites : none
'-- Invoked       : ufGroupsModification>UserForm_QueryClose
'-- Args          : cLstBoxes = groups listboxes ; cTxtBoxes = group-label textboxes
'-- Returns       : 0 = applied, or nothing to apply ; 1 = form incomplete (kept open)
'-- N.B           : a group change renames every sector-level object, whose ID starts with its group
'                   (Me>RenameSectorLevelObjects) ; the groups' data shapes are drawn again, with their
'                   default formatting
'-- N.B           : the existing groups are walked on a snapshot of their IDs : Rename re-adds at the end
'-- N.B           : the "modified" mark goes to a group whose members changed and whose label was kept
'                   (Me>GroupLabelAfterModification)
'----------------------------------------------------------
Public Function ModifyGroups( _
    ByRef cLstBoxes As Collection, _
    ByRef cTxtBoxes As Collection) As Integer

On Error GoTo ErrH:

Dim mxSct               As mxSector
Dim mxIDHdlr            As mxMapIDsHandler
Dim vCtrl               As Variant
Dim asPrevGroupIDs()    As String
Dim asPrevLabels()      As String
Dim sFormerLabel        As String
Dim abMembersChanged()  As Boolean
Dim bMembersChanged     As Boolean
Dim sTmpGrID            As String
Dim sPreviousGroupID    As String
Dim sGroupID            As String
Dim sLstBxPrefx         As String, sLstLblTxtBxPrefx As String
Dim sDfltSeparator      As String
Dim bGrpsLabelsChanged  As Boolean
Dim bGrpAdded           As Boolean, bGrpItemsChanged As Boolean
Dim bWatchStopped       As Boolean
Dim iNewGroupsCount     As Integer, iMapGroupsCount As Integer
Dim iGroupSerial        As Integer
Dim i                   As Long

    Set mxIDHdlr = Me.MapIDsHandler

    sLstBxPrefx = mxIDHdlr.SetControlName(peCLstBx, peLstMdfy, peLevel0, peGroup, peShape, peGroupObjType, "0")
    sLstLblTxtBxPrefx = mxIDHdlr.SetControlName(peCTxBox, peGrpLabl, peLevel0, peGroup, peShape, peGroupObjType, "0")
    sDfltSeparator = mxIDHdlr.IDsDefaultSeparator

    iMapGroupsCount = Me.ParentMap.GroupsCount

'---- Cases when Uform won't be unloaded because form is not properly filled
    
    '-- Controls if new groups have been added
    For Each vCtrl In cLstBoxes
        iGroupSerial = Val(mxIDHdlr.GetIDSerialNumber(vCtrl.Name))
        If iGroupSerial > iMapGroupsCount And vCtrl.ListCount > 0 Then
            If iGroupSerial > iNewGroupsCount Then iNewGroupsCount = iGroupSerial
        End If
    Next
    If iNewGroupsCount > iMapGroupsCount Then bGrpAdded = True
                
    '-- Controls, group by group, if the members have changed : each listbox against its own former group
    '   (the listboxes and the former groups share their index)
    If iMapGroupsCount > 0 Then
        ReDim abMembersChanged(1 To iMapGroupsCount)
        For i = 1 To iMapGroupsCount
            abMembersChanged(i) = GroupMembersChanged(Me.Item(i), cLstBoxes(sLstBxPrefx & i))
            If abMembersChanged(i) Then bGrpItemsChanged = True
        Next i
    End If
    If bGrpAdded Then bGrpItemsChanged = True
    
    '-- Controls if ListBoxes are non void
    If bGrpAdded Then
        For Each vCtrl In cLstBoxes
            i = Val(mxIDHdlr.GetIDSerialNumber(vCtrl.Name))
            If cTxtBoxes(sLstLblTxtBxPrefx & i) = vbNullString And vCtrl.ListCount = 0 Then
                'Nothing, ok for this test as listbox and associated textbox are empty
            ElseIf cTxtBoxes(sLstLblTxtBxPrefx & i) <> vbNullString And vCtrl.ListCount = 0 Then
                MsgBox GetText("UFM_UFGRMDFY_MSG_TEXT_GROUPSATLEASTONEITEM"), vbExclamation
                ModifyGroups = 1
                Exit Function
            End If
        Next
    End If
    
    '-- Controls if groups labels are non void and if they have been modified
    For Each vCtrl In cTxtBoxes
        i = Val(mxIDHdlr.GetIDSerialNumber(vCtrl.Name))
        If i <= Me.ParentMap.GroupsCount Then
            If vCtrl.Value <> Me.Item(i).GetLabel(peFCT_UFFRMT_LBLSETG_SHORTLBL) Then
                If vCtrl.Value = vbNullString And cLstBoxes(sLstBxPrefx & i).ListCount <> 0 Then
                    MsgBox GetText("UFM_UFGRMDFY_MSG_TEXT_GROUPSMUSTHAVELABEL"), vbExclamation
                    ModifyGroups = 1
                    Exit Function
                Else
                    bGrpsLabelsChanged = True
                    Exit For
                End If
            End If
        Else
            If vCtrl.Value = vbNullString And cLstBoxes(sLstBxPrefx & i).ListCount <> 0 Then
                MsgBox GetText("UFM_UFGRMDFY_MSG_TEXT_GROUPSMUSTHAVELABEL"), vbExclamation
                ModifyGroups = 1
                Exit Function
            End If
        End If
    Next
    


'---- Nothing modified : nothing to apply
    If Not bGrpAdded And Not bGrpsLabelsChanged And Not bGrpItemsChanged Then
        MsgBox GetText("UFM_UFGRMDFY_MSG_TEXT_NOMODIFICATIONDONE"), vbInformation
        ModifyGroups = 0
        Exit Function
    End If

'---- The former labels, as the form showed them (same reading as the checks above) : taken before
'     either case changes the groups - adding groups clears the collection
    If iMapGroupsCount > 0 Then
        ReDim asPrevLabels(1 To iMapGroupsCount)
        For i = 1 To iMapGroupsCount
            asPrevLabels(i) = Me.Item(i).GetLabel(peFCT_UFFRMT_LBLSETG_SHORTLBL)
        Next i
    End If

'---- What both cases start with : the watch stops - shapes are deleted and renamed (R1) ; it is
'     restarted by mxMap>ApplyDataToMap. The group values leave Map>Data under the current group keys.
'     The groups' data shapes go, with their attribute rows
    Me.ParentMap.MapShapes.MapShapesEventsWatch.StopWatching
    bWatchStopped = True
    EraseGroupsKeysFromData
    DeleteGroupsDataShapes

    If Not bGrpAdded Then

'---- Labels or items of the existing groups modified

        '-- the current IDs, before any rename moves a group in the collection
        ReDim asPrevGroupIDs(1 To iMapGroupsCount)
        For i = 1 To iMapGroupsCount
            asPrevGroupIDs(i) = Me.Item(i).GroupID
        Next i

        For Each vCtrl In cLstBoxes

            iGroupSerial = Val(mxIDHdlr.GetIDSerialNumber(vCtrl.Name))
            '-- a spare listbox (no group added : it is empty) has no former group
            If iGroupSerial > iMapGroupsCount Then GoTo NextListBox
            sGroupID = mxIDHdlr.MakeManualGroupGroupID(CStr(iGroupSerial))
            sPreviousGroupID = asPrevGroupIDs(iGroupSerial) 'no group added : the listboxes and the former groups share their index

    '-- Modifies Map>SectorsGroups
            With Me.ParentMap
                .SectorsGroups.Rename sPreviousGroupID, sGroupID
                With .SectorsGroups(sGroupID)
                    '-- a manual group ID : the label is the user's (same rule as Me>Load), never resolved
                    '   from the source matrix
                    .LabelStore = peI18N_TMODES_STORE_USERTYPED
                    .LongLabel = GroupLabelAfterModification(cTxtBoxes(sLstLblTxtBxPrefx & iGroupSerial).Value, _
                                                             asPrevLabels(iGroupSerial), abMembersChanged(iGroupSerial))
                    '-- not .GetLabel : the label table still holds the former groups (refreshed in
                    '   Me>FinishGroupsModification), and an ID may be reused
                    .ShortLabel = .LongLabel
                    .PseudoDShpId = .GroupID & sDfltSeparator & mxIDHdlr.GetIDWithoutGroupPrefix(.PseudoDShpId)
                End With
                ' Erases Members
                With .SectorsGroups(sGroupID).Members
                    For i = .Count To 1 Step -1
                        .Remove i
                    Next i
                End With
            End With

    '-- Modifies Map>Sectors
            For i = 0 To vCtrl.ListCount - 1
                Set mxSct = Me.ParentMap.Sectors(vCtrl.List(i, peCTL_CLSTBX_COLINDX_UFGMOD_SECTRPARENTEDID))
                With mxSct
                    .GroupID = sGroupID
                    .GroupedID = .GroupID & sDfltSeparator & mxIDHdlr.GetIDWithoutGroupPrefix(.GroupedID)
                    Me.Item(.GroupID).Members.Add .ParentedID, .ParentedID
                End With
            Next i

NextListBox:
        Next vCtrl

    Else

'---- New groups added

    '-- Creates Map>SectorsGroups
        If Not ciSectorsGroups Is Nothing Then Me.Clear
        Set Me.ParentMap.SectorsGroups = New mxSectorsGroups
        For i = 1 To iNewGroupsCount
            sTmpGrID = mxIDHdlr.MakeManualGroupGroupID(CStr(i))
            If i <= iMapGroupsCount Then
                sFormerLabel = asPrevLabels(i)
                bMembersChanged = abMembersChanged(i)
            Else
                sFormerLabel = vbNullString
                bMembersChanged = False
            End If
            Me.ParentMap.SectorsGroups.Add sTmpGrID
            With Me.ParentMap.SectorsGroups(sTmpGrID)
                .GroupID = .InstanceUID
                '-- a manual group ID : the label is the user's (same rule as Me>Load) ; the source matrix,
                '   which is the default store, knows no manual ID
                .LabelStore = peI18N_TMODES_STORE_USERTYPED
                .LongLabel = GroupLabelAfterModification(cTxtBoxes(sLstLblTxtBxPrefx & i).Value, sFormerLabel, bMembersChanged)
                .ShortLabel = .LongLabel 'N.B: short label = long label ; not .GetLabel, see the case above
                .PseudoDShpId = mxIDHdlr.MakeGroupPseudoShapeID(.GroupID)
            End With
        Next i

        Me.ParentMap.AreGroupsDefined = True
        Me.ParentMap.GroupsCount = iNewGroupsCount

    '-- Modifies Map>Sectors
        For Each vCtrl In cLstBoxes
            If vCtrl.ListCount > 0 Then
                iGroupSerial = Val(mxIDHdlr.GetIDSerialNumber(vCtrl.Name))
                sGroupID = mxIDHdlr.MakeManualGroupGroupID(CStr(iGroupSerial))
                For i = 0 To vCtrl.ListCount - 1
                    Set mxSct = Me.ParentMap.Sectors(vCtrl.List(i, peCTL_CLSTBX_COLINDX_UFGMOD_SECTRPARENTEDID))
                    With mxSct
                        .GroupID = sGroupID
                        .GroupedID = .GroupID & sDfltSeparator & mxIDHdlr.GetIDWithoutGroupPrefix(.GroupedID)
                    End With
                Next i
            End If
        Next vCtrl

    '-- Members and calculation settings of the new collection
        With Me.ParentMap.SectorsGroups
            .SetGroupsMembers
            .LoadCalcSettings
        End With

    End If

'---- What both cases end with
    FinishGroupsModification

    MsgBox GetText("UFM_UFGRMDFY_MSG_TEXT_GROUPSMODIFIED"), vbInformation
    ModifyGroups = 0

    Exit Function

ErrH:
    Dim lErrN As Long, sErrSrc As String, sErrDesc As String, lErrLine As Long
    lErrN = Err.Number
    sErrSrc = Err.Source
    sErrDesc = Err.Description
    lErrLine = Erl
    '-- the watch is not left stopped behind an error
    If bWatchStopped Then
        On Error Resume Next
        Me.ParentMap.MapShapes.MapShapesEventsWatch.StartWatching Me.ParentMap.MapSheet
        On Error GoTo 0
    End If
    fmodErrors_RaiseError lErrN, sErrSrc, "mxSectorsGroups.ModifyGroups", sErrDesc, lErrLine

End Function

'----------------------------------------------------------
'-- Purpose       : Applies the groups-assignment form, in place : the former groups keep their GroupID,
'                   a group added in the form takes a free one, every sector goes to the group of its
'                   top-level ancestor's row, then the same end as Me>ModifyGroups
'-- Prerequisites : none
'-- Invoked       : ufGroupsAssignment>UserForm_QueryClose
'-- Args          : avGroupRows       - 1-based (n x 3) : typed label | former GroupID ("" for a row added
'                                       in the form) | active (Boolean)
'                   dctSectorGroupRow - every top-level sector ParentedID -> its row (1..n) ; 0 = out of group
'-- Returns       : 0 = applied, or nothing to apply ; 1 = form incomplete (kept open)
'-- N.B           : deactivated = empty : a former row is always kept, a deactivated one stays as an empty
'                   group. A row added in the form is kept when active, with a label or a sector
'-- N.B           : refused, nothing changed : a sector in a deactivated row, a kept row without label, an
'                   active row without sector, two kept rows with the same label
'-- N.B           : only a group whose members change or whose label is retyped takes the typed label
'                   (Me>GroupLabelAfterModification) ; an untouched one keeps its label source, and stays
'                   translatable. The out-of-group bucket exists when a sector falls in it, last
'----------------------------------------------------------
Public Function ApplyGroupsAssignment( _
    ByVal avGroupRows As Variant, _
    ByVal dctSectorGroupRow As gpcDictionary) As Integer

    On Error GoTo ErrH:

Dim mxIDHdlr            As mxMapIDsHandler
Dim mxSct               As mxSector
Dim mxSctGrp            As mxSectorsGroup
Dim dctRowOfGroup       As gpcDictionary            'former GroupID -> its row
Dim dctTaken            As gpcDictionary            'GroupIDs in use, for the added groups
Dim alNewCount()        As Long                     'row -> top-level sectors it receives
Dim abChanged()         As Boolean                  'row -> its members change
Dim abKept()            As Boolean                  'row -> it is a group after the form
Dim asGroupID()         As String                   'row -> its GroupID
Dim asFormerLabel()     As String                   'row -> its label as the form showed it
Dim vKey                As Variant
Dim sLabel              As String
Dim sGroupID            As String
Dim sDefaultID          As String
Dim sTopID              As String
Dim sSep                As String
Dim lRows               As Long
Dim lRow                As Long
Dim lOther              As Long
Dim lFormerRow          As Long
Dim i                   As Long
Dim bModified           As Boolean
Dim bMembersChanged     As Boolean
Dim bRelabeled          As Boolean
Dim bOutOfGroup         As Boolean
Dim bWatchStopped       As Boolean

    Set mxIDHdlr = Me.MapIDsHandler
    sSep = mxIDHdlr.IDsDefaultSeparator
    sDefaultID = mxIDHdlr.GetIDDefaultGroupID
    lRows = UBound(avGroupRows, 1)
    ReDim alNewCount(0 To lRows)
    ReDim abChanged(0 To lRows)
    ReDim abKept(1 To lRows)
    ReDim asGroupID(1 To lRows)
    ReDim asFormerLabel(1 To lRows)

'---- The former rows : their group and their label, read as the form showed it
    Set dctRowOfGroup = New gpcDictionary
    For lRow = 1 To lRows
        asGroupID(lRow) = CStr(avGroupRows(lRow, 2))
        If Len(asGroupID(lRow)) > 0 Then
            dctRowOfGroup.Add asGroupID(lRow), lRow
            asFormerLabel(lRow) = Me.Item(asGroupID(lRow)).GetLabel(peFCT_UFFRMT_LBLSETG_SHORTLBL)
        End If
    Next lRow

'---- The top-level sectors : what each row receives, and which rows change. Out of group = row 0
    For Each mxSct In Me.ParentMap.Sectors
        If CInt(mxSct.Level) = peLevel1 Then
            If Not dctSectorGroupRow.Exists(mxSct.ParentedID) Then _
                Err.Raise peERR_ERRHDL_CODENBR_UNEXPECTEDACTION, "mxSectorsGroups.ApplyGroupsAssignment", _
                          "The form holds no row for the sector " & mxSct.ParentedID
            lRow = dctSectorGroupRow(mxSct.ParentedID)
            alNewCount(lRow) = alNewCount(lRow) + 1
            If dctRowOfGroup.Exists(mxSct.GroupID) Then
                lFormerRow = dctRowOfGroup(mxSct.GroupID)
            Else
                lFormerRow = 0
            End If
            If lFormerRow <> lRow Then
                abChanged(lFormerRow) = True
                abChanged(lRow) = True
                bModified = True
            End If
        End If
    Next mxSct

'---- 1. A sector left in a deactivated row refuses
    For Each vKey In dctSectorGroupRow.Keys
        lRow = dctSectorGroupRow(vKey)
        If lRow > 0 Then
            If Not CBool(avGroupRows(lRow, 3)) Then
                MsgBox Me.ParentMap.Parent.MapsLocalizer.GetTextWith("UFM_UFGRASGN_MSG_TEXT_SECTORINDEACTIVATEDGROUP", _
                           Me.ParentMap.Sectors(CStr(vKey)).GetLabel, CStr(avGroupRows(lRow, 1))), vbExclamation
                ApplyGroupsAssignment = 1
                Exit Function
            End If
        End If
    Next vKey

'---- 2. The rows that are groups after the form : a former row always, an added row when active with a
'     label or a sector. A kept row needs a label ; an active one, a sector
    For lRow = 1 To lRows
        sLabel = Trim$(CStr(avGroupRows(lRow, 1)))
        If Len(asGroupID(lRow)) > 0 Then
            abKept(lRow) = True
            If StrComp(CStr(avGroupRows(lRow, 1)), asFormerLabel(lRow), vbBinaryCompare) <> 0 Then bModified = True
        ElseIf CBool(avGroupRows(lRow, 3)) And (Len(sLabel) > 0 Or alNewCount(lRow) > 0) Then
            abKept(lRow) = True
            bModified = True
        End If
        If abKept(lRow) Then
            If Len(sLabel) = 0 Then
                MsgBox GetText("UFM_UFGRMDFY_MSG_TEXT_GROUPSMUSTHAVELABEL"), vbExclamation
                ApplyGroupsAssignment = 1
                Exit Function
            End If
            If CBool(avGroupRows(lRow, 3)) And alNewCount(lRow) = 0 Then
                MsgBox Me.ParentMap.Parent.MapsLocalizer.GetTextWith("UFM_UFGRASGN_MSG_TEXT_ACTIVEGROUPWITHOUTSECTOR", _
                           sLabel), vbExclamation
                ApplyGroupsAssignment = 1
                Exit Function
            End If
        End If
    Next lRow

'---- 3. Two groups with the same label refuse
    For lRow = 1 To lRows - 1
        If abKept(lRow) Then
            For lOther = lRow + 1 To lRows
                If abKept(lOther) Then
                    If StrComp(Trim$(CStr(avGroupRows(lRow, 1))), Trim$(CStr(avGroupRows(lOther, 1))), vbTextCompare) = 0 Then
                        MsgBox GetText("UFM_UFGRMDFY_MSG_TEXT_LABELSMUSTBEDIFFERENT"), vbExclamation
                        ApplyGroupsAssignment = 1
                        Exit Function
                    End If
                End If
            Next lOther
        End If
    Next lRow

'---- Nothing modified : nothing to apply
    If Not bModified Then
        MsgBox GetText("UFM_UFGRMDFY_MSG_TEXT_NOMODIFICATIONDONE"), vbInformation
        ApplyGroupsAssignment = 0
        Exit Function
    End If

'---- What the change starts with, as Me>ModifyGroups : the watch stops (R1) and is restarted by
'     mxMap>ApplyDataToMap ; the group values leave Map>Data under the current keys ; the groups'
'     data shapes go, with their attribute rows
    Me.ParentMap.MapShapes.MapShapesEventsWatch.StopWatching
    bWatchStopped = True
    EraseGroupsKeysFromData
    DeleteGroupsDataShapes

'---- The groups : an added row takes a free GroupID ; a row whose label or members change takes the
'     typed label ; an untouched row keeps its label and its source. A deactivated row is set aside,
'     not modified : no mark, and its source stays unless its label is retyped
    Set dctTaken = New gpcDictionary
    For Each mxSctGrp In ciSectorsGroups
        dctTaken.Add mxSctGrp.GroupID, True
    Next mxSctGrp
    For lRow = 1 To lRows
        If abKept(lRow) Then
            If Len(asGroupID(lRow)) = 0 Then
                asGroupID(lRow) = mxIDHdlr.MakeFreeGroupID(dctTaken)
                dctTaken.Add asGroupID(lRow), True
                Me.Add asGroupID(lRow)
                With Me.Item(asGroupID(lRow))
                    .GroupID = .InstanceUID
                    .PseudoDShpId = mxIDHdlr.MakeGroupPseudoShapeID(.GroupID)
                End With
            End If
            bRelabeled = (StrComp(CStr(avGroupRows(lRow, 1)), asFormerLabel(lRow), vbBinaryCompare) <> 0)
            bMembersChanged = abChanged(lRow) And CBool(avGroupRows(lRow, 3))
            If bRelabeled Or bMembersChanged Then
                With Me.Item(asGroupID(lRow))
                    .LabelStore = peI18N_TMODES_STORE_USERTYPED
                    .LongLabel = GroupLabelAfterModification(CStr(avGroupRows(lRow, 1)), asFormerLabel(lRow), bMembersChanged)
                    .ShortLabel = .LongLabel 'N.B: short label = long label ; not .GetLabel, see Me>ModifyGroups
                End With
            End If
        End If
    Next lRow

'---- Every sector follows the row of its top-level ancestor, read on its GroupedID before it changes
    For Each mxSct In Me.ParentMap.Sectors
        With mxSct
            sTopID = mxIDHdlr.GetIDParentedIDFromGroupedID(.GroupedID, peLevel1)
            If Not dctSectorGroupRow.Exists(sTopID) Then _
                Err.Raise peERR_ERRHDL_CODENBR_UNEXPECTEDACTION, "mxSectorsGroups.ApplyGroupsAssignment", _
                          "No top-level row for the sector " & .ParentedID & " (ancestor " & sTopID & ")"
            lRow = dctSectorGroupRow(sTopID)
            If lRow = 0 Then
                sGroupID = sDefaultID
                bOutOfGroup = True
            Else
                sGroupID = asGroupID(lRow)
            End If
            If .GroupID <> sGroupID Then
                .GroupID = sGroupID
                .GroupedID = .GroupID & sSep & mxIDHdlr.GetIDWithoutGroupPrefix(.GroupedID)
            End If
        End With
    Next mxSct

'---- The out-of-group bucket : rebuilt last when a sector falls in it, removed when none does. Same
'     set-up as Me>Load (its key follows AreGroupsStatic)
    If dctTaken.Exists(sDefaultID) Then Me.Remove sDefaultID
    If bOutOfGroup Then
        Me.Add sDefaultID
        With Me.Item(sDefaultID)
            .GroupID = .InstanceUID
            .PseudoDShpId = mxIDHdlr.MakeGroupPseudoShapeID(.GroupID)
            .LabelStore = peI18N_TMODES_STORE_ADDINSTRARRAY
            .LabelI18nKey = IIf(Me.ParentMap.AreGroupsStatic, _
                                "PJT_SECTGRPS_OBJ_LBEL_DEFAULTGROUP", "PJT_SECTGRPS_OBJ_LBEL_OUTOFGROUP")
            .LongLabel = GetText(.LabelI18nKey, Me.ParentMap.Language)
            .ShortLabel = .LongLabel
        End With
    End If

    Me.ParentMap.AreGroupsDefined = True
    Me.ParentMap.GroupsCount = Me.Count

'---- Members, from the sectors : every list emptied first
    For Each mxSctGrp In ciSectorsGroups
        With mxSctGrp.Members
            For i = .Count To 1 Step -1
                .Remove i
            Next i
        End With
    Next mxSctGrp
    Me.SetGroupsMembers

'---- The same end as Me>ModifyGroups
    FinishGroupsModification

    MsgBox GetText("UFM_UFGRMDFY_MSG_TEXT_GROUPSMODIFIED"), vbInformation
    ApplyGroupsAssignment = 0

    Exit Function

ErrH:
    Dim lErrN As Long, sErrSrc As String, sErrDesc As String, lErrLine As Long
    lErrN = Err.Number: sErrSrc = Err.Source: sErrDesc = Err.Description: lErrLine = Erl
    '-- the watch is not left stopped behind an error
    If bWatchStopped Then
        On Error Resume Next
        Me.ParentMap.MapShapes.MapShapesEventsWatch.StartWatching Me.ParentMap.MapSheet
        On Error GoTo 0
    End If
    fmodErrors_RaiseError lErrN, sErrSrc, "mxSectorsGroups.ApplyGroupsAssignment", sErrDesc, lErrLine

End Function

'----------------------------------------------------------
'-- Purpose       : Deletes the groups' data shapes - labels and charts - and their attribute rows
'-- Prerequisites : the shapes watch is stopped (Me>ModifyGroups)
'-- Invoked       : Me>ModifyGroups, >ApplyGroupsAssignment
'-- Args          : none
'-- N.B           : collected first, deleted then : a loop that deletes from the collection it walks skips
'                   the item after each deletion. The rows go in one batch (gpcTable>RemoveRows) : the
'                   shape's own, and its series labels' (series name & "_" & n)
'----------------------------------------------------------
Private Sub DeleteGroupsDataShapes()

    On Error GoTo ErrH:

Dim cToDelete   As Collection
Dim dctRows     As gpcDictionary
Dim mxDShp      As Variant 'mxDataShape
Dim mxLbl       As mxDataSeriesLabel
Dim vUID        As Variant

    Set cToDelete = New Collection
    Set dctRows = New gpcDictionary

    With Me.ParentMap

        For Each mxDShp In .DataShapes
            If mxDShp.IsGroupShape Then
                cToDelete.Add mxDShp.InstanceUID
                dctRows(mxDShp.InstanceUID) = True
                If mxDShp.BuiltInShapeObj.HasChart Then
                    For Each mxLbl In mxDShp.DataChart.DataSeriesLabels
                        dctRows(mxLbl.InstanceUID) = True
                    Next mxLbl
                End If
            End If
        Next mxDShp

        .MapShapes.MapShapesAttributesTable.RemoveRows dctRows
        For Each vUID In cToDelete
            .DataShapes.DeleteDataShape CStr(vUID)
        Next vUID
        .MapShapes.Update

    End With

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxSectorsGroups.DeleteGroupsDataShapes", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Renames every sector-level object after its sector's group : the sector shapes, the
'                   sector data shapes, their series and their series labels - in the attributes table,
'                   in the collections' keys, in the model and in Excel
'-- Prerequisites : Map>Sectors carry their new GroupID ; the groups' data shapes are deleted
'                   (Me>DeleteGroupsDataShapes) ; the shapes watch is stopped
'-- Invoked       : Me>FinishGroupsModification
'-- Args          : none
'-- N.B           : one rule for all : the group prefix of the name is replaced by the sector's new group.
'                   A series is named group & data key & token, and the data key of a sector chart is the
'                   sector's code, which does not change ; a label is named after its series
'-- N.B           : three steps : the plan, every old name -> its new name ; the table, where
'                   gpcTable>RenameRows checks every name before writing any, so a missing row raises
'                   while nothing has changed ; the objects, in batches that rebuild each collection once,
'                   since a Collection cannot rename a key
'----------------------------------------------------------
Private Sub RenameSectorLevelObjects()

    On Error GoTo ErrH:

Dim mxIDHdlr        As mxMapIDsHandler
Dim dctSctShps      As gpcDictionary        'sector shape UID -> new
Dim dctDShps        As gpcDictionary        'data shape UID -> new
Dim dctSeries       As gpcDictionary        'series UID -> new
Dim dctLabels       As gpcDictionary        'series label UID -> new
Dim dctRows         As gpcDictionary        'attributes row -> new : shapes, data shapes, series labels
Dim mxSctShp        As mxSectorShape
Dim mxDShp          As Variant 'mxDataShape
Dim mxSrs           As mxDataSeries
Dim mxLbl           As mxDataSeriesLabel
Dim vNewUID         As Variant
Dim sNewGroupID     As String
Dim sSep            As String

    Set mxIDHdlr = Me.ParentMap.MapIDsHandler
    sSep = mxIDHdlr.IDsDefaultSeparator
    Set dctSctShps = New gpcDictionary
    Set dctDShps = New gpcDictionary
    Set dctSeries = New gpcDictionary
    Set dctLabels = New gpcDictionary
    Set dctRows = New gpcDictionary

    With Me.ParentMap

'---- 1. The plan : nothing changes yet
        For Each mxSctShp In .SectorShapes
            sNewGroupID = .Sectors(mxSctShp.SectorParentedID).GroupID
            If mxIDHdlr.GetIDGroupID(mxSctShp.InstanceUID) <> sNewGroupID Then
                dctSctShps.Add mxSctShp.InstanceUID, sNewGroupID & sSep & mxIDHdlr.GetIDWithoutGroupPrefix(mxSctShp.InstanceUID)
                dctRows.Add mxSctShp.InstanceUID, dctSctShps.Item(mxSctShp.InstanceUID)
            End If
        Next mxSctShp

        For Each mxDShp In .DataShapes
            If mxDShp.IsGroupShape Then _
                Err.Raise peERR_ERRHDL_CODENBR_UNEXPECTEDACTION, "mxSectorsGroups.RenameSectorLevelObjects", _
                          "A group data shape is still drawn : " & mxDShp.InstanceUID
            sNewGroupID = .Sectors(mxDShp.SectorParentedID).GroupID
            If mxIDHdlr.GetIDGroupID(mxDShp.InstanceUID) <> sNewGroupID Then
                dctDShps.Add mxDShp.InstanceUID, sNewGroupID & sSep & mxIDHdlr.GetIDWithoutGroupPrefix(mxDShp.InstanceUID)
                dctRows.Add mxDShp.InstanceUID, dctDShps.Item(mxDShp.InstanceUID)
                If mxDShp.BuiltInShapeObj.HasChart Then
                    For Each mxSrs In mxDShp.DataChart.DataSeriesCollection
                        dctSeries.Add mxSrs.InstanceUID, sNewGroupID & sSep & mxIDHdlr.GetIDWithoutGroupPrefix(mxSrs.InstanceUID)
                    Next mxSrs
                    For Each mxLbl In mxDShp.DataChart.DataSeriesLabels
                        dctLabels.Add mxLbl.InstanceUID, sNewGroupID & sSep & mxIDHdlr.GetIDWithoutGroupPrefix(mxLbl.InstanceUID)
                        dctRows.Add mxLbl.InstanceUID, dctLabels.Item(mxLbl.InstanceUID)
                    Next mxLbl
                End If
            End If
        Next mxDShp

'---- 2. The table first : a missing row raises here, before anything else has changed
        .MapShapes.MapShapesAttributesTable.RenameRows dctRows

'---- 3. The objects
        .SectorShapes.RenameSectorShapes dctSctShps
        .DataShapes.RenameDataShapes dctDShps
        For Each vNewUID In dctDShps.Items
            Set mxDShp = .DataShapes(CStr(vNewUID))
            If mxDShp.BuiltInShapeObj.HasChart Then
                mxDShp.DataChart.DataSeriesCollection.RenameSeriesSet dctSeries
                mxDShp.DataChart.DataSeriesLabels.RenameLabels dctLabels
            End If
        Next vNewUID
        .MapShapes.Update

    End With

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxSectorsGroups.RenameSectorLevelObjects", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : The end both cases of Me>ModifyGroups share : the sector-level names follow their
'                   group, groups, sectors and the groups' label rows are saved, the group boxes measured, the group values
'                   computed, the groups' data shapes drawn, and the data applied to the whole map
'-- Prerequisites : Map>SectorsGroups and Map>Sectors hold the new groups ; the groups' data shapes are
'                   deleted ; the shapes watch is stopped
'-- Invoked       : Me>ModifyGroups, >ApplyGroupsAssignment
'-- Args          : none
'-- N.B           : Always through Me.ParentMap.SectorsGroups : when groups are added, Me is the former
'                   collection, replaced on the map
'-- N.B           : the group boxes are measured before the group shapes are drawn on their centres
'----------------------------------------------------------
Private Sub FinishGroupsModification()

    On Error GoTo ErrH:

    RenameSectorLevelObjects

    With Me.ParentMap
        .SectorsGroups.SaveToSheet
        .Sectors.SaveToSheet
        .MapLabels.RefreshGroups
        .MapLabels.Save
        .MapBackupSheet.SaveFlagsProjectFlags
        .SectorsGroups.SetGroupsDimensions
        .SectorsGroups.CalculateAllValues
        .DataShapes.CreateGroupsDataShapes
        .ApplyDataToMap
    End With

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxSectorsGroups.FinishGroupsModification", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : A group's label once the groups are modified : as the user typed it, or the former
'                   one marked "modified" when its members changed
'-- Prerequisites : none
'-- Invoked       : Me>ModifyGroups, >ApplyGroupsAssignment
'-- Args          : sTypedLabel     - the label textbox of the group
'                   sFormerLabel    - the label the form showed for it ; "" for a new group
'                   bMembersChanged - True when the group's members changed
'-- Returns       : the label to store
'-- N.B           : a label the user typed is kept as typed : the mark is for a label left as it was,
'                   whose group does not hold what it says any more
'-- N.B           : a label already marked is not marked twice : left as it was through a second
'                   modification, it read "... (modifie) (modifie)"
'----------------------------------------------------------
Private Function GroupLabelAfterModification( _
    ByVal sTypedLabel As String, _
    ByVal sFormerLabel As String, _
    ByVal bMembersChanged As Boolean) As String

    On Error GoTo ErrH:

Dim sMark   As String

    GroupLabelAfterModification = sTypedLabel
    If StrComp(sTypedLabel, sFormerLabel, vbBinaryCompare) <> 0 Then Exit Function    'typed by the user
    If Not bMembersChanged Then Exit Function

    sMark = GetText("PJT_SECTGRPS_OBJ_LBEL_MODIFIEDLABEL", Me.ParentMap.Language)
    If Len(sMark) = 0 Then Exit Function
    If StrComp(Right$(sTypedLabel, Len(sMark)), sMark, vbBinaryCompare) = 0 Then Exit Function

    GroupLabelAfterModification = sTypedLabel & sMark

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxSectorsGroups.GroupLabelAfterModification", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : True when a group's listbox no longer holds exactly the group's members
'-- Prerequisites : none
'-- Invoked       : Me>ModifyGroups
'-- Args          : mxSctGrp - the former group
'                   oLstBox  - its listbox in the groups-modification form
'-- Returns       : True when a sector was added to the group or taken from it
'-- N.B           : the count first, then every listed sector : the same count with every one a member
'                   is the same set (a sector is listed once)
'-- N.B           : As Object, not a typed MSForms control (see the multipage page lesson)
'----------------------------------------------------------
Private Function GroupMembersChanged(ByVal mxSctGrp As mxSectorsGroup, ByVal oLstBox As Object) As Boolean

    On Error GoTo ErrH:

Dim j   As Long

    If mxSctGrp.Members.Count <> oLstBox.ListCount Then
        GroupMembersChanged = True
        Exit Function
    End If
    For j = 0 To oLstBox.ListCount - 1
        If Not mxSctGrp.IsAGroupMember(oLstBox.List(j, peCTL_CLSTBX_COLINDX_UFGMOD_SECTRPARENTEDID)) Then
            GroupMembersChanged = True
            Exit Function
        End If
    Next j

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxSectorsGroups.GroupMembersChanged", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : How many distinct groups the sectors of one level belong to
'-- Prerequisites : Sectors are loaded and carry their GroupID
'-- Invoked       : mxUfCtrlEventsHFormatting2>SyncClassificationControls
'-- Args          : sLevel - the level key
'-- Returns       : the count ; 1 means the whole level sits in a single group
'-- N.B           : the map-wide GroupsCount is not the right measure : a map may hold four
'                   groups and still have every one of its regions in the same one, where
'                   coloring by group would paint a flat single color
'----------------------------------------------------------
Public Function DistinctGroupsAtLevel(ByVal sLevel As String) As Integer

    On Error GoTo ErrH:

Dim mxSct As mxSector
Dim dct   As gpcDictionary

    Set dct = New gpcDictionary
    For Each mxSct In Me.ParentMap.Sectors
        If mxSct.Level = sLevel Then
            If Not dct.Exists(mxSct.GroupID) Then dct(mxSct.GroupID) = 1
        End If
    Next

    DistinctGroupsAtLevel = CInt(dct.Count)

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxSectorsGroups.DistinctGroupsAtLevel", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Wrapper over MapsLocalizer.GetText
'-- Prerequisites : none
'-- Invoked       : Me>GroupLabelAfterModification, >InitDynamic, >InitStatic, >ModifyGroups
'-- Args          : sStringID - the string ID
'                   sLang     - the language ; "" = the interface one
'-- Returns       : the localized text
'----------------------------------------------------------
Private Function GetText(ByVal sStringID As String, Optional ByVal sLang As String = "") As String

    On Error GoTo ErrH:
    
    GetText = Me.ParentMap.Parent.MapsLocalizer.GetText(sStringID, sLang)

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxSectorsGroups.GetText", Err.Description, Erl

End Function


'----------------------------------------------------------
' Events (Class)
'----------------------------------------------------------
Private Sub Class_Initialize()
    Set ciSectorsGroups = New Collection
End Sub
