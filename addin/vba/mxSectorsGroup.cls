VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "mxSectorsGroup"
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
' Class name    : mxSectorsGroup
' Hierarchy     : ThisWorkbook > mxMaps > mxMap > mxSectorsGroups > mxSectorsGroup
' Purpose       : One sector group : its labels (with translation store), box geometry,
'                 member sectors and aggregated value
' Depends on    : mxSectorsGroups, mxSectorShape, mxMap, mxMapIDsHandler, mxData
'
'------------------------------------------------------------------------------


'--------------------------------------
' Properties
'--------------------------------------
' Parent                                mxSectorsGroups                     Read-Write  : write-once
' ParentMap                             mxMap                               Read-Write  : also wires MapIDsHandler
' MapIDsHandler                         mxMapIDsHandler                     Read-Only   : set through ParentMap
' InstanceUID                           String                              Read-Write  : collection key (= GroupID)
' GroupID                               String                              Read-Write  : group identifier
'
' LongLabel                             String                              Read-Write  : long label (user or resolved)
' ShortLabel                            String                              Read-Write  : short label (user or resolved)
' DefaultShortLabel                     String                              Read-Write  : native short label from the source
' DefaultLongLabel                      String                              Read-Write  : native long label from the source
' LabelStore                            peI18N_TMODES_STORES                Read-Write  : which store resolves the label
' LabelI18nKey                          String                              Read-Write  : i18n key for interface-stored labels
' TranslationSheetCodeName              String                              Read-Write  : codename of the translations sheet
'
' PseudoDShpId                          String                              Read-Write  : pseudo shape ID of the group
' Top                                   Long                                Read-Write  : group box top
' Left                                  Long                                Read-Write  : group box left
' Height                                Long                                Read-Write  : group box height
' Width                                 Long                                Read-Write  : group box width
' Members                               Collection                          Read-Write  : member sectors ParentedIDs
' HasMembers                            Boolean                             Read-Only   : False for an empty group - a deactivated one
'--------------------------------------

'--------------------------------------
' Methods
'--------------------------------------
' Public  SetGroupDimensions            ()                                              : derives the group box from its sector shapes
' Public  GetLabel                      (Optional ByVal _
'                                         eLblSetting As peFCT_UFFRMT_LBLSETGS = _
'                                           peFCT_UFFRMT_LBLSETG_LONGLBL) As String     : resolves the group label per its store
' Public  ResolveLabel                  ([ByVal eLblSetting As peFCT_UFFRMT_LBLSETGS]) _
'                                                                            As String  : the rule itself ; what the label table calls
' Public  CalculateValue                (ByVal sDShpTypeTokenID As String)              : computes the group value for one token
' Public  IsAGroupMember                (ByVal sSctrParentedID As String) as Boolean      : True when the sector belongs to the group
'--------------------------------------

Option Explicit

'----- Class properties variables
Private cpParent                        As mxSectorsGroups
Private cpParentMap                     As mxMap
Private cpMapIDsHandler                 As mxMapIDsHandler
Private cpInstanceUID                   As String
Private cpGroupID                       As String
Private cpLongLabel                     As String
Private cpShortLabel                    As String
Private cpDefaultLongLabel              As String
Private cpDefaultShortLabel             As String
Private cpLabelStore                    As peI18N_TMODES_STORES   '0 = map-source store by default
Private cpLabelI18nKey                  As String                 'i18n key (interface store)
Private cpPseudoShpId                   As String
Private cpTop                           As Long
Private cpLeft                          As Long
Private cpHeight                        As Long
Private cpWidth                         As Long
Private cpMembers                       As Collection
Private cpTranslationSheetCodeName      As String


'----------------------------------------------------------
' Properties
'----------------------------------------------------------

''''''''''''''
' Parent
''''''''''''''
Public Property Set Parent(NewParent As mxSectorsGroups)
    If (cpParent Is Nothing) Or (NewParent Is Nothing) Then Set cpParent = NewParent
End Property

Public Property Get Parent() As mxSectorsGroups
    Set Parent = cpParent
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
' InstanceUID
''''''''''''''
Public Property Let InstanceUID(ByVal sInstanceUID As String)
      cpInstanceUID = sInstanceUID
End Property

Public Property Get InstanceUID() As String
    InstanceUID = cpInstanceUID
End Property

''''''''''''''
' GroupID
''''''''''''''
Public Property Let GroupID(ByVal sGroupID As String)
      cpGroupID = sGroupID
End Property

Public Property Get GroupID() As String
    GroupID = cpGroupID
End Property

''''''''''''''
' LongLabel
''''''''''''''
Public Property Let LongLabel(ByVal sLongLabel As String)
      cpLongLabel = sLongLabel
End Property

Public Property Get LongLabel() As String
    LongLabel = cpLongLabel
End Property

''''''''''''''
' ShortLabel
''''''''''''''
Public Property Let ShortLabel(ByVal sShortLabel As String)
      cpShortLabel = sShortLabel
End Property

Public Property Get ShortLabel() As String
    ShortLabel = cpShortLabel
End Property

''''''''''''''
' DefaultShortLabel
''''''''''''''
Public Property Let DefaultShortLabel(ByVal sDefaultShortLabel As String)
    cpDefaultShortLabel = sDefaultShortLabel
End Property

Public Property Get DefaultShortLabel() As String
    DefaultShortLabel = cpDefaultShortLabel
End Property

''''''''''''''
' DefaultLongLabel
''''''''''''''
Public Property Let DefaultLongLabel(ByVal sDefaultLongLabel As String)
    cpDefaultLongLabel = sDefaultLongLabel
End Property

Public Property Get DefaultLongLabel() As String
    DefaultLongLabel = cpDefaultLongLabel
End Property

''''''''''''''
' LabelStore
''''''''''''''
Public Property Let LabelStore(ByVal eLabelStore As peI18N_TMODES_STORES)
    cpLabelStore = eLabelStore
End Property

Public Property Get LabelStore() As peI18N_TMODES_STORES
    LabelStore = cpLabelStore
End Property

''''''''''''''
' LabelI18nKey
''''''''''''''
Public Property Let LabelI18nKey(ByVal sLabelI18nKey As String)
    cpLabelI18nKey = sLabelI18nKey
End Property

Public Property Get LabelI18nKey() As String
    LabelI18nKey = cpLabelI18nKey
End Property

''''''''''''''
' TranslationSheetCodeName
''''''''''''''
Public Property Let TranslationSheetCodeName(ByVal sTranslationSheetCodeName As String)
    cpTranslationSheetCodeName = sTranslationSheetCodeName
End Property

Public Property Get TranslationSheetCodeName() As String
    TranslationSheetCodeName = cpTranslationSheetCodeName
End Property

''''''''''''''
' PseudoDShpId
''''''''''''''
Public Property Let PseudoDShpId(ByVal sPseudoShpId As String)
      cpPseudoShpId = sPseudoShpId
End Property

Public Property Get PseudoDShpId() As String
    PseudoDShpId = cpPseudoShpId
End Property

''''''''''''''
' Top
''''''''''''''
Public Property Let top(ByVal lTop As Long)
    cpTop = lTop
End Property

Public Property Get top() As Long
    top = cpTop
End Property

''''''''''''''
' Left
''''''''''''''
Public Property Let Left(ByVal lLeft As Long)
      cpLeft = lLeft
End Property

Public Property Get Left() As Long
    Left = cpLeft
End Property

''''''''''''''
' Height
''''''''''''''
Public Property Let Height(ByVal lHeight As Long)
      cpHeight = lHeight
End Property

Public Property Get Height() As Long
    Height = cpHeight
End Property

''''''''''''''
' Width
''''''''''''''
Public Property Let Width(ByVal lWidth As Long)
      cpWidth = lWidth
End Property

Public Property Get Width() As Long
    Width = cpWidth
End Property

''''''''''''''
' Members
''''''''''''''
Public Property Set Members(ByVal cMembers As Collection)
    On Error GoTo ErrH:
    Set cpMembers = cMembers
    Exit Property
ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxSectorsGroup.Members(Set)", Err.Description, Erl
End Property

Public Property Get Members() As Collection
    On Error GoTo ErrH:
    Set Members = cpMembers
    Exit Property
ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxSectorsGroup.Members(Get)", Err.Description, Erl
End Property

''''''''''''''
' HasMembers
''''''''''''''
Public Property Get HasMembers() As Boolean
    On Error GoTo ErrH:
    HasMembers = (cpMembers.Count > 0)
    Exit Property
ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxSectorsGroup.HasMembers(Get)", Err.Description, Erl
End Property


'----------------------------------------------------------
' Methods
'----------------------------------------------------------

'----------------------------------------------------------
'-- Purpose       : Derives the group box (Top / Left / Height / Width) from all its sector shapes
'-- Prerequisites : existing sector shapes on the map
'-- Invoked       : mxSectorsGroups>SetGroupsDimensions
'-- Args          : cGroupShapes - this group's sector shapes (never empty)
'----------------------------------------------------------
Public Sub SetGroupDimensions(ByVal cGroupShapes As Collection)

    On Error GoTo ErrH:

Dim mxSctShp    As mxSectorShape
Dim oShp        As Shape
Dim dblLeft     As Double
Dim dblTop      As Double
Dim dblRight    As Double
Dim dblBottom   As Double
Dim bFirst      As Boolean

    bFirst = True

    For Each mxSctShp In cGroupShapes
        Set oShp = mxSctShp.BuiltInShapeObj
        If bFirst Then
            dblLeft = oShp.Left
            dblTop = oShp.top
            dblRight = oShp.Left + oShp.Width
            dblBottom = oShp.top + oShp.Height
            bFirst = False
        Else
            If oShp.Left < dblLeft Then dblLeft = oShp.Left
            If oShp.top < dblTop Then dblTop = oShp.top
            If oShp.Left + oShp.Width > dblRight Then dblRight = oShp.Left + oShp.Width
            If oShp.top + oShp.Height > dblBottom Then dblBottom = oShp.top + oShp.Height
        End If
    Next

    Me.Left = dblLeft
    Me.top = dblTop
    Me.Width = dblRight - dblLeft
    Me.Height = dblBottom - dblTop

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxSectorsGroup.SetGroupDimensions", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Computes the group aggregated value for one token, per Me>Parent calc settings
'-- Prerequisites : calc mode and level set for the token in Me>Parent>CalcSettings ; a weight token too
'                   for a weighted average
'-- Invoked       : mxSectorsGroups>CalculateAllValues, >CalculateValuesForDShpType
'-- Args          : sDShpTypeTokenID = the DataShapeTypeToken ID
'-- N.B           : an empty group writes no value : the coloring, its classes and the legends read a
'                   group without value as unclassified (mxMapColoring>GetLevelDataValues, >GetGroupClassIndex)
'-- N.B           : a group with sectors but no numeric value to aggregate writes the "not defined" text,
'                   as a sector without data (mxData>InitDataTable) : its data shapes stay, and read it so
'-- N.B           : the values are those of the members at the calc level (mxData>GroupNumericValues) ;
'                   the count counts values, not sectors
'----------------------------------------------------------
Public Sub CalculateValue(ByVal sDShpTypeTokenID As String)

    On Error GoTo ErrH:

Dim avValues()      As Variant
Dim avWeights()     As Variant
Dim vGrpValue       As Variant
Dim eMode           As peFCT_UFFRMT_GRPCALCN_OPTIONS
Dim sWeightTokenID  As String
Dim sNotDefined     As String
Dim lCount          As Long

    If Not Me.HasMembers Then Exit Sub

    sNotDefined = Me.ParentMap.Parent.MapsLocalizer.GetText("WKS_DTASHEET_CLL_VLUE_NOTDEFINED")
    eMode = CLng(Me.Parent.GetCalcMode(sDShpTypeTokenID))
    If eMode = peFCT_UFFRMT_GRPCALCN_WEIGHTEDAVERAGE Then
        sWeightTokenID = Me.Parent.GetCalcWeightToken(sDShpTypeTokenID)
        If Len(sWeightTokenID) = 0 Then _
            Err.Raise peERR_ERRHDL_CODENBR_UNEXPECTEDACTION, "mxSectorsGroup.CalculateValue", _
                      "A weighted average without weight token for " & sDShpTypeTokenID
    End If

'---- The values to aggregate, and their weights for a weighted average
    lCount = Me.ParentMap.Data.GroupNumericValues(sDShpTypeTokenID, Me.Members, _
                 Me.Parent.GetCalcLevel(sDShpTypeTokenID), sWeightTokenID, avValues, avWeights)

'---- The value, or "not defined" when there is nothing to aggregate
    If lCount = 0 Then
        vGrpValue = sNotDefined
    Else
        With ThisWorkbook.Maps.MapsNumbersUtils
        Select Case eMode
            Case peFCT_UFFRMT_GRPCALCN_SUM
                vGrpValue = .ValuesSum(avValues)
            Case peFCT_UFFRMT_GRPCALCN_AVERAGE
                vGrpValue = .ValuesSum(avValues) / lCount
            Case peFCT_UFFRMT_GRPCALCN_MEDIAN
                vGrpValue = .ValuesMedian(avValues)
            Case peFCT_UFFRMT_GRPCALCN_MINIMUM
                vGrpValue = .ValuesMinimum(avValues)
            Case peFCT_UFFRMT_GRPCALCN_MAXIMUM
                vGrpValue = .ValuesMaximum(avValues)
            Case peFCT_UFFRMT_GRPCALCN_COUNT
                vGrpValue = CDbl(lCount)
            Case peFCT_UFFRMT_GRPCALCN_WEIGHTEDAVERAGE
                vGrpValue = .ValuesWeightedAverage(avValues, avWeights)
                If IsEmpty(vGrpValue) Then vGrpValue = sNotDefined
            Case Else
                Err.Raise peERR_ERRHDL_CODENBR_UNEXPECTEDACTION, "mxSectorsGroup.CalculateValue", _
                          "Unknown group calc mode for " & sDShpTypeTokenID & " : " & eMode
        End Select
        End With
    End If

'---- Adds value to the sDShpTypeTokenID-List
    Me.ParentMap.Data.AddToList sDShpTypeTokenID, Me.PseudoDShpId, vGrpValue

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxSectorsGroup.CalculateValue", Err.Description, Erl

End Sub



'----------------------------------------------------------
'-- Purpose       : Checks whether the given sector belongs to the group
'-- Prerequisites : none
'-- Invoked       : mxSectorsGroups>GroupMembersChanged
'-- Args          : sSctrParentedID = the sector ParentedID
'-- Returns       : True / False
'----------------------------------------------------------
Public Function IsAGroupMember(ByVal sSctrParentedID As String) As Boolean

Dim v As Variant

    On Error Resume Next
    v = Me.Members(sSctrParentedID)
    IsAGroupMember = (Err.Number = 0)
    Err.Clear: On Error GoTo 0

End Function

'----------------------------------------------------------
'-- Purpose       : Resolves the group label according to its LabelStore : localized (interface),
'                   verbatim (user) or map-source (native, translated per sheet)
'-- Prerequisites : Me>LabelStore is set
'-- Invoked       : mmodCustomRibbon>SelectBySectXMLBuilder ; mxDataShape>GetLabelFromShapeID ;
'                   mxDataShapeLabel>SetSectorLabelText ; mxLegendShapes>AppendGroupsToClassLabels,
'                   >ComputeGroupInputs ; mxMapShapeText>InitText ; mxSectorsGroups>ModifyGroups ;
'                   mxUfCtrlEventsHGrpsModification>AddGrps ; ufGroupsModification>UserForm_Activate
'-- Args          : eLblSetting = short or long label (default long)
'-- Returns       : the resolved label
'-- N.B           : the map's label table answers when it holds this group. ResolveLabel below is
'                   the rule itself, which the table calls at build time - GetLabel calling it
'                   back would loop
'----------------------------------------------------------
Public Function GetLabel( _
    Optional ByVal eLblSetting As peFCT_UFFRMT_LBLSETGS = peFCT_UFFRMT_LBLSETG_LONGLBL) As String

    On Error GoTo ErrH:

    If Not Me.ParentMap Is Nothing Then
        If Me.ParentMap.MapLabels.HasGroup(Me.GroupID) Then
            GetLabel = Me.ParentMap.MapLabels.GroupLabel(Me.GroupID, eLblSetting)
            Exit Function
        End If
    End If
    GetLabel = ResolveLabel(eLblSetting)

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxSectorsGroup.GetLabel", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Resolves the group label according to its LabelStore : localized (interface),
'                   verbatim (user) or map-source (native, translated per sheet)
'-- Prerequisites : Me>LabelStore is set
'-- Invoked       : Me>GetLabel ; mxMapLabels>ResolveGroupsInto
'-- Args          : eLblSetting = short or long label (default long)
'-- Returns       : the resolved label
'----------------------------------------------------------
Public Function ResolveLabel( _
    Optional ByVal eLblSetting As peFCT_UFFRMT_LBLSETGS = peFCT_UFFRMT_LBLSETG_LONGLBL, _
    Optional ByVal sLang As String = vbNullString) As String

    On Error GoTo ErrH:

Dim oTransWbk   As Workbook
Dim sDfltGrpTxt As String
Dim sMatrixKey  As String
Dim eGrpTxtType As peOBJ_MAPSRC_TXTTYPES

    '-- the language is a paramter since the label table resolves every available one, not just
    '   the map's : omitted, it is the map's, which is what every caller but the table wants
    If Len(sLang) = 0 Then sLang = Me.ParentMap.Language

    Select Case Me.LabelStore
        
        Case peI18N_TMODES_STORE_ADDINSTRARRAY
            ResolveLabel = ThisWorkbook.Maps.MapsLocalizer.GetText(Me.LabelI18nKey, sLang)
            
        Case peI18N_TMODES_STORE_USERTYPED
            ResolveLabel = Me.LongLabel 'user value, used as is
        
        Case Else  'peI18N_TMODES_STORE_MAPTRANSMATRIX
            If eLblSetting = peFCT_UFFRMT_LBLSETG_SHORTLBL Then
                eGrpTxtType = peOBJ_MAPSRC_TXTTYPE_SHORTGROUPLABEL
                sDfltGrpTxt = Me.DefaultShortLabel
                If Len(sDfltGrpTxt) = 0 Then sDfltGrpTxt = Me.DefaultLongLabel  'if short label is empty, uses long label
            Else
                eGrpTxtType = peOBJ_MAPSRC_TXTTYPE_LONGGROUPLABEL
                sDfltGrpTxt = Me.DefaultLongLabel
            End If
            '-- the matrix is looked for in its owner's workbook : the source for static groups, the
            '   groups list for dynamic ones (same rule as mxSectorsGroups>Load). Recomputed, not held :
            '   a workbook reference kept here would die with a closed library
            '-- the key follows the matrix : the source's own matrix is keyed by the padded GroupID,
            '   a groups list's matrix by the raw code (see mxMapIDsHandler>UnpadGroupID)
            If Me.ParentMap.AreGroupsStatic Then
                Set oTransWbk = Me.ParentMap.MapSourceSheet.MapTranslationWorkbook
                sMatrixKey = Me.GroupID
            Else
                Set oTransWbk = ThisWorkbook.Maps.MapsGroupsListSheet.GroupsListTranslationWorkbook(Me.ParentMap.GrpsLstSheetCodeName)
                sMatrixKey = Me.MapIDsHandler.UnpadGroupID(Me.GroupID)
            End If
            ResolveLabel = ThisWorkbook.Maps.MapsLocalizer.GetLocalizedMapItemText( _
                oTransWbk, Me.TranslationSheetCodeName, sLang, _
                sMatrixKey, eGrpTxtType, sDfltGrpTxt)
    
    End Select

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxSectorsGroup.ResolveLabel", Err.Description, Erl

End Function


'----------------------------------------------------------
' Events (Class)
'----------------------------------------------------------
Private Sub Class_Initialize()
    #If mxDEBUG Then
    plSectorsGroupInstances = plSectorsGroupInstances + 1
    #End If
    Set cpMembers = New Collection
End Sub

Private Sub Class_Terminate()
    #If mxDEBUG Then
    plSectorsGroupInstances = plSectorsGroupInstances - 1
    #End If
End Sub

