VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "mxDataShapes"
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
' Class name    : mxDataShapes
' Hierarchy     : ThisWorkbook > mxMaps > mxMap > mxDataShapes
' Purpose       : Collection and factory of mxDataShape objects (charts and labels)
' Depends on    : mxMap, mxMapIDsHandler, mxDataShape, mxDataShapeLabel, mxDataShapeBarChart,
'                 mxDataShapeCircleChart, mxDataShapePieChart, mxDataShapeType,
'                 mxDataShapeTypeToken, mxDataChart, mxDataSeries, mxSectorShape,
'                 mxSectorsGroup, mxDataShapesFormatter, mxGeoSheetTransform, gpcTable, gpcSortableList
'
'------------------------------------------------------------------------------

'--------------------------------------
' Properties
'--------------------------------------
' Count                                 Long                                Read-Only   : data shapes count
' NewEnum                               IUnknown                            Read-Only   : enumerator for For Each (hidden member)
' Item                                  Variant                             Read-Write  : by index or InstanceUID (default member ; holds mxDataShape)
' Parent                                mxMap                               Read-Write  : write-once ; parent map
' ParentMap                             mxMap                               Read-Write  : also wires MapIDsHandler and DataShapesFormatter
' MapIDsHandler                         mxMapIDsHandler                     Read-Only   : set through ParentMap
' DataShapesFormatter                   mxDataShapesFormatter               Read-Only   : the formatting operator
'--------------------------------------

'--------------------------------------
' Methods
'--------------------------------------
' Private CreateNewDataShape            (ByVal eXlShapeType) As Object                  : creates a new mxDataShape by shape type
' Private AddDataShape                  (ByRef oShp As Shape, ByVal mxDShp As Object)   : adds a data shape to the collection
' Public  RenameDataShapes              (ByVal dctOldToNew As gpcDictionary)            : renames a set of data shapes : UID, group, Excel name, collection key
' Public  RemoveItemFromCollection      (ByVal vIndexOrInstanceUID As Variant)          : removes one data shape from the collection
' Public  DeleteDataShape               (ByVal vIndexOrInstanceUID As Variant)          : removes one data shape and deletes its drawn shape
' Public  Load                          ()                                              : rebuilds the collection from the sheet
' Public  Clear                         ()                                              : empties the collection
' Private ReleaseDataShape              (ByVal mxDtaShp As mxDataShape)                 : breaks one data shape's reference cycles
' Public  CreateAllDataShapes           ()                                              : creates every data shape on map init
' Public  CreateGroupsDataShapes        ()                                              : creates the group data shapes
' Friend  ModifyDataShapes              ()                                              : rebuilds data shapes per the data-choice form
' Private CaptureCarriedChart           (ByVal mxOldDShp As Variant, _
'                                        ByVal dctTokenRenames As gpcDictionary, _
'                                        ByRef ctCarried As ctCarriedChart)             : reads what a chart changing family hands over
' Private ApplyCarriedChart             (ByVal mxNewDShp As Variant, _
'                                        ByRef ctCarried As ctCarriedChart, _
'                                        ByVal eOldDShpType, ByVal eNewDShpType, _
'                                        ByVal dctTokenRenames As gpcDictionary)        : gives the new chart what the old one had
' Private CarryDataLabelRow             (ByVal sOldLblUID As String, _
'                                        ByVal sNewLblUID As String, _
'                                        ByVal eOldDShpType, ByVal eNewDShpType)        : copies a data label's row onto the new label's
' Private CarriedControlFunctions       (ByVal eOldDShpType, ByVal eNewDShpType) _
'                                                                  As gpcDictionary     : the ufFormatting2 controls whose state follows
' Private DeleteDataShapesBatch         (ByVal dctUIDs As gpcDictionary)                : deletes a set of data shapes in one batch (items, then shapes by index)
' Public  HasHiddenChartsOfType         (ByVal oChartParentShape As Shape) As Boolean   : a chart of the same type is hidden, on any level
' Public  HasVisibleChartsOfType        (ByVal sTypeInstanceUID As String) As Boolean   : a chart of a type is shown, on any level
' Public  ModifyDataShapesChartType     (ByVal exlChtType As XlChartType, _
'                                       ByRef oChartParentShape As Shape)               : changes the chart type and related objects
' Private DrawDataShapes                (Optional ByVal bGroupsOnly As Boolean)         : draws the data shapes
'--------------------------------------


Option Explicit

'----- Class instance variable
Private ciDataShapes                    As Collection

'----- Class properties variables
Private cpParent                        As mxMap
Private cpParentMap                     As mxMap
Private cpMapIDsHandler                 As mxMapIDsHandler
Private cpDataShapesFormatter            As mxDataShapesFormatter

'----- Class variables
'-- What a chart changing family hands over to its new chart (Me>CaptureCarriedChart, >ApplyCarriedChart)
Private Type ctCarriedChart
    sPositionP                  As String
    iPositionV                  As Integer
    iPositionH                  As Integer
    iOffsetV                    As Integer
    iOffsetH                    As Integer
    dblAnchorX                  As Double           'the chart's anchor point on the sheet (mxDataChart>GetAnchorOffset)
    dblAnchorY                  As Double
    bHasTitle                   As Boolean
    sglTitleFontSize            As Single
    lTitleFontColor             As Long
    bTitleFillVisible           As Boolean
    lTitleFillColor             As Long
    sglTitleFillTransparency    As Single
    bTitleLineVisible           As Boolean
    lTitleLineColor             As Long
    sglTitleLineTransparency    As Single
    dctData                     As gpcDictionary    'NEW token -> Array(fill visible, fill color, fill transparency, label shown, old label UID)
End Type


'----------------------------------------------------------
' Properties
'----------------------------------------------------------

Public Property Get Count() As Long
    Count = ciDataShapes.Count
End Property

Public Property Get NewEnum() As IUnknown
Attribute NewEnum.VB_UserMemId = -4
    Set NewEnum = ciDataShapes.[_NewEnum]
End Property

Public Property Set Item(ByVal vIndexOrInstanceUID As Variant, ByVal vItem As mxDataShape)
    Set ciDataShapes.Item(vIndexOrInstanceUID) = vItem
End Property

Public Property Get Item(ByVal vIndexOrInstanceUID As Variant) As mxDataShape
Attribute Item.VB_UserMemId = 0
    Set Item = ciDataShapes.Item(vIndexOrInstanceUID)
End Property

''''''''''''''
' Parent
''''''''''''''
Public Property Set Parent(ByVal mxParent As mxMap)
    If (cpParent Is Nothing) Or (mxParent Is Nothing) Then Set cpParent = mxParent
End Property

Public Property Get Parent() As mxMap
    Set Parent = cpParent
End Property

''''''''''''''
' ParentMap
''''''''''''''
Public Property Set ParentMap(ByVal mxParentMap As mxMap)
    Set cpParentMap = mxParentMap
    If mxParentMap Is Nothing Then Set MapIDsHandler = Nothing Else Set MapIDsHandler = mxParentMap.MapIDsHandler
    If Not cpDataShapesFormatter Is Nothing Then Set cpDataShapesFormatter.ParentMap = mxParentMap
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
' DataShapesFormatter
''''''''''''''
Private Property Set DataShapesFormatter(ByVal mxDataShapesFormatter As mxDataShapesFormatter)
    Set cpDataShapesFormatter = mxDataShapesFormatter
End Property

Public Property Get DataShapesFormatter() As mxDataShapesFormatter
    Set DataShapesFormatter = cpDataShapesFormatter
End Property


'----------------------------------------------------------
' Methods
'----------------------------------------------------------


'----------------------------------------------------------
'-- Purpose       : creates a new mxDataShape object according to shape type
'-- Prerequisites : none
'-- Invoked       : DrawDataShapes, Load, ModifyDataShapesChartType
'-- Args          : shape type as variant
'----------------------------------------------------------

'----------------------------------------------------------
'-- Purpose       : Creates the data shape object matching an Excel shape type : a label, or a
'                   circle, bar or pie chart
'-- Prerequisites : Me>ParentMap is bound
'-- Invoked       : Me>DrawDataShapes, >Load, >ModifyDataShapesChartType
'-- Args          : eXlShapeType - the Excel chart / shape type
'-- Returns       : the new object, of the mxDataShape family
'----------------------------------------------------------
Private Function CreateNewDataShape(ByVal eXlShapeType) As Object

    On Error GoTo ErrH:

Dim mxDShp As Object 'mxDataShape
Dim mxDShpLbl As mxDataShapeLabel
Dim mxDShpCcl As mxDataShapeCircleChart
Dim mxDShpBar As mxDataShapeBarChart
Dim mxDShpPie As mxDataShapePieChart
    
    With Me.ParentMap
    
    If eXlShapeType = .Parent.MapsChartTypes.DefaultBuiltinTypeForDShapeLabel Then
        Set mxDShpLbl = New mxDataShapeLabel
        Set mxDShp = mxDShpLbl
    Else
        With .DataShapeTypes
        Select Case .GetDShapeTypeFromXlChartType(eXlShapeType)
            Case peOBJ_MTYPES_DSHPTYP_CCLCHART
                Set mxDShpCcl = New mxDataShapeCircleChart
                Set mxDShp = mxDShpCcl
            Case peOBJ_MTYPES_DSHPTYP_BARCHART
                Set mxDShpBar = New mxDataShapeBarChart
                Set mxDShp = mxDShpBar
            Case peOBJ_MTYPES_DSHPTYP_PIECHART
                Set mxDShpPie = New mxDataShapePieChart
                Set mxDShp = mxDShpPie
        End Select
        End With
    End If
    
    End With

    Set CreateNewDataShape = mxDShp

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataShapes.CreateNewDataShape", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : adds DataShape to collection defining its properties
'-- Prerequisites : existing DataShape, created in CreateNewDataShape
'-- Invoked       : Me>DrawDataShapes, >Load, >ModifyDataShapesChartType
'-- Args          : underlying excel shape, DataShape
'-- Returns       : DataShape
'----------------------------------------------------------
Private Function AddDataShape( _
    ByRef oShp As Shape, _
    ByVal mxDShp As Object, _
    Optional ByVal vHasChart As Variant) 'As mxDataShape

    On Error GoTo ErrH:
        
'---- Sets DataShape properties
    
    Dim bHasChart As Boolean
    If IsMissing(vHasChart) Then bHasChart = oShp.HasChart Else bHasChart = CBool(vHasChart)
    
    '-- Inherited properties (except .MapShapeText ; see below) plus .Parent and .ParentMap
    With mxDShp
        Set .Parent = Me
        Set .ParentMap = Me.ParentMap
        .LayerID = Me.MapIDsHandler.GetIDDefaultLayerIDFromObjectType(mxDShp)
        Set .BuiltInShapeObj = oShp

        '.Visible
        .Placement = xlFreeFloating

        If Not Me.ParentMap.LoadingInProgress Then _
            .BuiltInShapeObj.Name = Me.MapIDsHandler.MakeDataShapeID(.BuiltInShapeObj.Name, .LayerID)
        .InstanceUID = .BuiltInShapeObj.Name
        .ShapeUID = .InstanceUID
        .Level = Me.MapIDsHandler.GetLvlFromID(.ShapeUID)

    '-- Own properties
        .GroupID = Me.MapIDsHandler.GetIDGroupID(.ShapeUID)
        .DataShapeTypeTokenID = Me.MapIDsHandler.GetDataShapeTypeTokenID(.ShapeUID)
        .DataShapeTypeTokenSerialID = Me.MapIDsHandler.GetIDSerialID(.ShapeUID)
        .IsGroupShape = Me.MapIDsHandler.IsGroupLevel(.Level)
        If .IsGroupShape = False Then
            .SectorParentedID = Me.MapIDsHandler.GetIDParentedIDFromGroupedID(.ShapeUID, .Level)
        Else
            .SectorParentedID = Me.Parent.SectorsGroups(.GroupID).PseudoDShpId 'N.B: groups DataShape objects are not related to a sector
        End If
        
        'Properties specific to mxDataShapeXChart objects
        If bHasChart Then
            With .DataChart
            Set .Parent = mxDShp
            Set .ParentMap = Me.ParentMap
            Set .Chart = oShp.Chart
            Set .Shape = oShp
            .ShapeName = oShp.Name
            Set .DataSeriesCollection.ParentMap = Me.ParentMap
            Set .DataSeriesLabels.ParentMap = Me.ParentMap
            'N.B.: DataSeriesLabels and DataSeriesCollection are implemented after this procedure in Me>DrawDataShapes, Me>Load or Me>ModifyDataShapesChartType
            End With
        End If
        
        'Properties specific to mxDataShapeLabel objects
        If TypeName(mxDShp) = "mxDataShapeLabel" Then
            Select Case True
                Case Me.MapIDsHandler.IsType(.DataShapeTypeTokenID, peSector, peLabel)
                    .LabelType = peOBJ_MTYPES_LBLTYPE_SECTOR
                Case Me.MapIDsHandler.IsType(.DataShapeTypeTokenID, peLabelShape, peLabel)
                    .LabelType = peOBJ_MTYPES_LBLTYPE_STANDALONE
            End Select
            'N.B: AutonomousLabelSize is stored in BuiltInShapeObj.Title ; see property in mxDataShapeLabel
            Dim sTitle As String
            sTitle = .BuiltInShapeObj.Title
            If sTitle = vbNullString Then
                .AutonomousLabelSize = -1
            Else
                .AutonomousLabelSize = CInt(sTitle)
            End If
        End If
                
        .Height = .BuiltInShapeObj.Height
        .Width = .BuiltInShapeObj.Width
        .top = .BuiltInShapeObj.top
        .Left = .BuiltInShapeObj.Left
        
        .Visible = (.BuiltInShapeObj.Visible = msoTrue)
                
        Dim gpcTbl As gpcTable
        Set gpcTbl = Me.ParentMap.MapShapes.MapShapesAttributesTable
        .DefaultPositionP = Me.MapIDsHandler.SetSuffixDefaultSectorShapeSuffix
        .DefaultPositionV = peFCT_UFFRMT_POSITNSV_MIDDLE
        .DefaultPositionH = peFCT_UFFRMT_POSITNSH_CENTER
        .DefaultOffsetV = 2
        .DefaultOffsetH = 2
        If Not Me.ParentMap.LoadingInProgress Then
            .PositionP = .DefaultPositionP
            .PositionV = .DefaultPositionV
            .PositionH = .DefaultPositionH
            .OffsetV = .DefaultOffsetV
            .OffsetH = .DefaultOffsetH
        Else
            .PositionP = gpcTbl(peTBL_MSHPATTS_POSITNP, .InstanceUID)
            .PositionV = gpcTbl(peTBL_MSHPATTS_POSITNV, .InstanceUID)
            .PositionH = gpcTbl(peTBL_MSHPATTS_POSITNH, .InstanceUID)
            .OffsetV = gpcTbl(peTBL_MSHPATTS_OFFSETV, .InstanceUID)
            .OffsetH = gpcTbl(peTBL_MSHPATTS_OFFSETH, .InstanceUID)
        End If
                                        
    '-- Inherited properties : .MapShapeText
        'N.B: .MapShapeText is initialized at mxDataShapeX initialization ; see class events section of each DataShape subtype classes
        With .MapShapeText
            '.Parent, .ParentMap
            Set .Parent = mxDShp
            Set .ParentMap = Me.ParentMap
            '.TextBuiltInParent
            .InitTextBuiltInParent
            '.Text, .FontSize, .FontColor, .DigitsCount, .IsNumberFormatInPercent
            If Me.ParentMap.LoadingInProgress Then
                .ReloadTextAndFormatting
            Else
                .InitTextAndFormatting
                .DisplayText .TextVisible
                '-- a label is fitted again : its text has just reached the shape, and its size follows the text
                If TypeName(mxDShp) = "mxDataShapeLabel" Then mxDShp.FormatTextWrapping
            End If
        End With
                
    End With
                                
'---- Adds DataShape to collection, sets function and exits
    ciDataShapes.Add mxDShp, mxDShp.InstanceUID
    Set AddDataShape = mxDShp
        
    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataShapes.AddDataShape", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Renames a set of data shapes : UID, group, Excel name and collection key - the
'                   collection is rebuilt once, in its order. A chart's series and labels are renamed
'                   apart (mxDataSeriesCollection>RenameSeriesSet, mxDataSeriesLabels>RenameLabels)
'-- Prerequisites : dctOldToNew maps current InstanceUIDs (its keys) to new ones (its items) ; a new UID
'                   is the former one under another group prefix
'-- Invoked       : mxSectorsGroups>RenameSectorLevelObjects
'-- Args          : dctOldToNew - old InstanceUID -> new InstanceUID ; a data shape absent from it keeps its name
'-- N.B           : Fail-loud : a name of dctOldToNew that is not in the collection raises - after the
'                   renames, which the caller has made safe by renaming the attributes table first
'----------------------------------------------------------
Public Sub RenameDataShapes(ByVal dctOldToNew As gpcDictionary)

    On Error GoTo ErrH:

Dim cRenamed    As Collection
Dim mxDShp      As Variant 'mxDataShape
Dim sNewUID     As String
Dim lRenamed    As Long

    If dctOldToNew.Count = 0 Then Exit Sub

    Set cRenamed = New Collection
    For Each mxDShp In ciDataShapes
        If dctOldToNew.Exists(mxDShp.InstanceUID) Then
            sNewUID = dctOldToNew.Item(mxDShp.InstanceUID)
            mxDShp.InstanceUID = sNewUID
            mxDShp.ShapeUID = sNewUID
            mxDShp.GroupID = Me.MapIDsHandler.GetIDGroupID(sNewUID)
            mxDShp.BuiltInShapeObj.Name = sNewUID
            lRenamed = lRenamed + 1
        End If
        cRenamed.Add mxDShp, mxDShp.InstanceUID
    Next mxDShp
    Set ciDataShapes = cRenamed

    If lRenamed <> dctOldToNew.Count Then _
        Err.Raise peERR_ERRHDL_CODENBR_UNEXPECTEDACTION, "mxDataShapes.RenameDataShapes", _
                  dctOldToNew.Count & " data shapes to rename, " & lRenamed & " found"

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataShapes.RenameDataShapes", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : removes DataShape from collection
'-- Prerequisites : existing DataShape in Me
'-- Invoked       : Me>DeleteDataShape, >ModifyDataShapesChartType
'-- Args          : index or UID of DataShape
'----------------------------------------------------------
Public Sub RemoveItemFromCollection(ByVal vIndexOrInstanceUID As Variant)
    
    On Error GoTo ErrH:
    
    ReleaseDataShape Item(vIndexOrInstanceUID)
    ciDataShapes.Remove vIndexOrInstanceUID

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataShapes.RemoveItemFromCollection", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : removes DataShape from collection and deletes drawn shape
'-- Prerequisites : existing DataShape in Me
'-- Invoked       : Me>ModifyDataShapes ; mxMap>RollbackDShpTypesDataDShapes ;
'                   mxSectorsGroups>DeleteGroupsDataShapes
'-- Args          : index or UID of DataShape
'----------------------------------------------------------
Public Sub DeleteDataShape(ByVal vIndexOrInstanceUID As Variant)
    
    On Error GoTo ErrH:
    
    Me.ParentMap.MapFormatter.DeleteShape ciDataShapes(vIndexOrInstanceUID).BuiltInShapeObj.Name
    RemoveItemFromCollection vIndexOrInstanceUID

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataShapes.DeleteDataShape", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Deletes every drawn sector-label shape, and drops the attribute rows they orphan.
'                   The type itself stays : the D00 slot is reserved and every metamodel
'                   consumer keeps resolving it (see mxDataShapeTypes>AddDataShapeType)
'-- Prerequisites : the map is drawn - DataShapeTypes holds the reserved sector-label type
'-- Invoked       : ufDataChoice>UserForm_QueryClose, when AreSectorLabelsDrawn goes True -> False
'-- Args          : none
'-- N.B           : a sector label has no container : its type holds one data token, D00
'                   (mxDataShapeTypes>InitDTypesAndDTypeTokens), and its shapes end with it.
'-- N.B           : runs before mxMap>UpdateDTypesAndDShapes, whose Me>ModifyDataShapes then saves
'                   the attributes table, resets MapShapesEventsWatch and rebuilds the legend -
'                   none of that is redone here
'-- N.B           : batch deletion for performance reasons
'----------------------------------------------------------
Public Sub DeleteSectorLabelDataShapes()

    On Error GoTo ErrH:

Dim mxDShpType      As mxDataShapeType
Dim mxToken         As mxDataShapeTypeToken
Dim mxDShp          As Variant 'mxDataShape
Dim dctLabels       As gpcDictionary
Dim sTokenID        As String
Dim bTokenFound     As Boolean
Dim bMpGrpd         As Boolean

    With Me.MapIDsHandler

'---- The sector-label token, which the reserved type must hold
    sTokenID = .SetSectorLabelSuffix
    For Each mxDShpType In Me.ParentMap.DataShapeTypes
        If .IsType(mxDShpType.InstanceUID, peSector, peLabel) Then
            For Each mxToken In mxDShpType.Tokens
                If mxToken.TokenID = sTokenID Then
                    bTokenFound = True
                    Exit For
                End If
            Next mxToken
            Exit For
        End If
    Next mxDShpType
    If Not bTokenFound Then _
        Err.Raise peERR_ERRHDL_CODENBR_SECTORLABELTYPEMISSING, "mxDataShapes.DeleteSectorLabelDataShapes", _
            "No registered type holds the sector-label token " & sTokenID & " (" & _
            Me.ParentMap.DataShapeTypes.Count & " type(s)) : the reserved sector-label type is " & _
            "created at every drawing and must always resolve."

    End With

'---- The labels, in one For Each : a Collection index rescans the list (O(n2)), and the token comes
'     from the model - no COM read per data shape
    Set dctLabels = New gpcDictionary
    For Each mxDShp In ciDataShapes
        If mxDShp.DataShapeTypeTokenID = sTokenID Then dctLabels.Add mxDShp.InstanceUID, True
    Next

    If dctLabels.Count > 0 Then
    '-- a grouped map holds its labels inside the group : the batch needs them top-level (the same
    '   ungroup / regroup as Me>DrawDataShapes)
        bMpGrpd = Me.ParentMap.Grouped
        If bMpGrpd Then Me.ParentMap.MapFormatter.UnGroupShapes
        DeleteDataShapesBatch dctLabels
        If bMpGrpd Then Me.ParentMap.MapFormatter.GroupShapes
    End If

'---- Drops the attribute rows the deletion orphaned
    Me.ParentMap.MapShapes.RemoveTokenFromMapShapesAttributesTable sTokenID

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataShapes.DeleteSectorLabelDataShapes", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : loads DataShapes collection : every map object of the sheet but the sectors,
'                   backgrounds, legends and geocoded objects, which have their own loaders
'-- Prerequisites : implemented ActiveMap.DataShapes
'-- Invoked       : mxMaps>LoadMap
'----------------------------------------------------------
Public Sub Load()

    On Error GoTo ErrH:

Dim oShp        As Shape
Dim mxDShp      As Variant 'mxDataShape
Dim oShpName    As String
Dim bHasChart   As Boolean

    With Me.MapIDsHandler
    
    For Each oShp In Me.Parent.MapSheet.Shapes
        oShpName = oShp.Name
        If .IsShapeAMapObject(oShpName) And _
          Not .IsType(oShpName, peSector, peShape) And _
          Not .IsType(oShpName, peBackground, peShape) And _
          Not .GetMapObjectType(oShpName) = peLegendObjType And _
          Not .GetMapObjectType(oShpName) = peGeocodedObjectObjType Then
          
            bHasChart = oShp.HasChart
            If bHasChart Then
                Set mxDShp = CreateNewDataShape(oShp.Chart.ChartType)
            Else
                Set mxDShp = CreateNewDataShape(oShp.AutoShapeType)
            End If
            AddDataShape oShp, mxDShp

            If bHasChart Then
                With mxDShp.DataChart
                .DataSeriesCollection.LoadDataSeriesCollection
                .DataSeriesLabels.LoadDSeriesLabels
                End With
            End If
        End If
    Next
    
    End With
    
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataShapes.Load", Err.Description, Erl
    
End Sub

'----------------------------------------------------------
'-- Purpose       : Breaks every reference cycle held by one data shape, so that dropping it
'                   from the collection actually destroys it
'-- Prerequisites : none - a Nothing argument is a no-op
'-- Invoked       : Me>Clear, >RemoveItemFromCollection
'-- Args          : mxDtaShp - the data shape to release
'-- N.B           : a data shape owns two islands - its MapShapeText, whose Parent points
'                   back, and its DataChart with its series and labels. Neither dies on a
'                   plain Remove, and both hold ParentMap : one orphan pins the whole map.
'                   Single point of truth : Clear and RemoveItemFromCollection were twins,
'                   and only Clear was right
'----------------------------------------------------------
Private Sub ReleaseDataShape(ByVal mxDtaShp As mxDataShape)

    On Error GoTo ErrH:

    If mxDtaShp Is Nothing Then Exit Sub

    If Not mxDtaShp.MapShapeText Is Nothing Then
        Set mxDtaShp.MapShapeText.Parent = Nothing      'shape <-> text cycle
        Set mxDtaShp.MapShapeText.ParentMap = Nothing
    End If
    If Not mxDtaShp.DataChart Is Nothing Then
        mxDtaShp.DataChart.ReleaseChart                 'shape <-> chart cycle, plus the chart's own two
        Set mxDtaShp.DataChart = Nothing
    End If
    Set mxDtaShp.Parent = Nothing
    Set mxDtaShp.ParentMap = Nothing

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataShapes.ReleaseDataShape", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : clears collection
'-- Prerequisites : existing collection
'-- Invoked       : mxMap>ReleaseMap, >RollbackDShpTypesDataDShapes
'----------------------------------------------------------
Public Sub Clear()
   
On Error GoTo ErrH:

Dim mxDtaShp As mxDataShape

    For Each mxDtaShp In ciDataShapes
        ReleaseDataShape mxDtaShp
    Next
    Set ciDataShapes = New Collection       'Deletes descending bounds

'---- Breaks the formatter cycle wired at Class_Initialize
    If Not cpDataShapesFormatter Is Nothing Then Set cpDataShapesFormatter.Parent = Nothing
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataShapes.Clear", Err.Description, Erl
    
End Sub

'----------------------------------------------------------
'-- Purpose       : creates mxDataShape objects on map initialization
'-- Prerequisites : Me.Parent>SectorsGroups ; >SectorShapes; >DataShapeTypes; ParentMap>MapShapes
'-- Invoked       : mxMap>InitDShpTypesDataDShapes
'----------------------------------------------------------
Public Sub CreateAllDataShapes()

    On Error GoTo ErrH:
        
'---- Draws DataShapes
    DrawDataShapes
   
'---- Saves MapShape objects attributes table
    Me.ParentMap.MapShapes.SaveMapShapesAttributesTable
  
'---- Adds DataShapes to Map>MapShapes
    Me.Parent.MapShapes.Update

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataShapes.CreateAllDataShapes", Err.Description, Erl
        
End Sub

'----------------------------------------------------------
'-- Purpose       : creates groups DataShape objects
'-- Prerequisites : Me.Parent>SectorsGroups ; >SectorShapes; >DataShapeTypes; ParentMap>MapShapes
'-- Invoked       : mxSectorsGroups>FinishGroupsModification
'----------------------------------------------------------
Public Sub CreateGroupsDataShapes()

    On Error GoTo ErrH:
                
'---- Draws DataShapes
    DrawDataShapes True

'---- Saves MapShape objects attributes table
    Me.ParentMap.MapShapes.SaveMapShapesAttributesTable

'---- Adds DataShapes to Map>MapShapes
    Me.Parent.MapShapes.Update
     
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataShapes.CreateGroupsDataShapes", Err.Description, Erl
        
End Sub

'----------------------------------------------------------
'-- Purpose       : modifies DataShapes according to user's choice in ufDataChoice
'-- Prerequisites : existing mxMap
'-- Invoked       : mxMap>UpdateDTypesAndDShapes
'-- N.B           : a type of standalone labels has no container token : its shapes carry their data
'                   token, and are found by it when the type or one of its tokens is deleted
'----------------------------------------------------------
Friend Sub ModifyDataShapes()


    On Error GoTo ErrH:

Dim mxPrntMp            As mxMap
Dim mxDShp              As Variant 'mxDataShape
Dim mxDShpType          As mxDataShapeType
Dim mxDShpTypeToken     As mxDataShapeTypeToken
Dim oGeoTransform       As mxGeoSheetTransform
Dim asCommonTypes(), asToDeleteTypes(), asTypesWithNewTokens(), asTypesWithNewChartType()
Dim dctShapesBySuffix   As gpcDictionary
Dim gpcCommonTokens     As gpcSortableList, gpcToDeleteTokens As gpcSortableList
Dim sTypeTokenID        As String
Dim sSuffix             As String, sTypeID  As String, sTokenID As String
Dim sShapeSuffix        As String
Dim bNewDShapesToDraw   As Boolean
Dim bSctLblsDrawn       As Boolean
Dim bMpGrpd             As Boolean
Dim dctToDelete         As gpcDictionary
Dim iColumnIndex1       As Long, iColumnIndex2 As Long
Dim n                   As Long, i As Long, j As Long

    Set mxPrntMp = Me.ParentMap
    Set gpcCommonTokens = New gpcSortableList
    Set gpcToDeleteTokens = New gpcSortableList


'---- Identifies common DTypes and new DTypes : implements asCommonTypes

    n = 0
    ' for each type in DataShapeTypes
    For Each mxDShpType In mxPrntMp.DataShapeTypes
        ' if type doesn't exist in DataShapeTypesBackup
        If Not mxPrntMp.DataShapeTypesBackup.Exists(mxDShpType.InstanceUID) Then
            ' then type.isnew = true and mxDShpTypeToken.IsNew = True for each token
            mxDShpType.IsNew = True
            For Each mxDShpTypeToken In mxDShpType.Tokens
                mxDShpTypeToken.IsNew = True
            Next
            bNewDShapesToDraw = True
        ' else type is present both in DataShapeTypesBackup and in DataShapeTypes
        Else
            ReDim Preserve asCommonTypes(0 To n)
            asCommonTypes(n) = mxDShpType.InstanceUID
            n = n + 1
        End If
    Next


'---- Identifies DTypes to delete : implements asToDeleteTypes
    n = 0
    ' for each type DataShapeTypesBackup
    For Each mxDShpType In mxPrntMp.DataShapeTypesBackup
        ' if type doesn't exist in DataShapeTypes
        If Not mxPrntMp.DataShapeTypes.Exists(mxDShpType.InstanceUID) Then
            ' then type to delete
            ReDim Preserve asToDeleteTypes(0 To n)
            asToDeleteTypes(n) = mxDShpType.InstanceUID
            n = n + 1
        End If
    Next
    

'---- For each type present both in DataShapeTypesBackup and in DataShapeTypes
'     Identifies common tokens or tokens to delete : implements gpcCommonTokens and gpcToDeleteTokens using asCommonTypes
'     Updates tokens if DataSource was modified : implements asTypesWithNewTokens

    '-- common tokens
    If Not fmodArraysFunctions.IsArrayEmpty(asCommonTypes) Then
    For i = LBound(asCommonTypes, 1) To UBound(asCommonTypes, 1)
        'gpcCommonTokens.Clear
        ' Sets type .IsNew property
        mxPrntMp.DataShapeTypes(asCommonTypes(i)).IsNew = False
        Dim bTypeHasNewToken As Boolean
        bTypeHasNewToken = False
        ' for each token in DataShapeTypes
        For Each mxDShpTypeToken In mxPrntMp.DataShapeTypes(asCommonTypes(i)).Tokens
            'if token doesn't exist in DataShapeTypesBackup
            On Error Resume Next
            sTypeTokenID = mxPrntMp.DataShapeTypesBackup(asCommonTypes(i)).Tokens(mxDShpTypeToken.TokenID).TokenID
            If sTypeTokenID = vbNullString Then
                ' then token.isnew = true
                mxDShpTypeToken.IsNew = True
                bTypeHasNewToken = True
            ' else token is present both in DataShapeTypesBackup and in DataShapeTypes
            Else
                gpcCommonTokens.Add sTypeTokenID, asCommonTypes(i)
                mxDShpTypeToken.IsNew = False
            End If
            sTypeTokenID = vbNullString
            Err.Clear
            On Error GoTo ErrH:
        Next
        If bTypeHasNewToken Then
            ReDim Preserve asTypesWithNewTokens(0 To n)
            asTypesWithNewTokens(n) = asCommonTypes(i)
            n = n + 1
        End If
    
    '-- tokens to delete
        ' for each token in DataShapeTypesBackup
        sTypeTokenID = vbNullString
        For Each mxDShpTypeToken In mxPrntMp.DataShapeTypesBackup(asCommonTypes(i)).Tokens
            'if token doesn't exist in DataShapeTypes
            On Error Resume Next
            sTypeTokenID = mxPrntMp.DataShapeTypes(asCommonTypes(i)).Tokens(mxDShpTypeToken.TokenID).TokenID
            If sTypeTokenID = vbNullString Then
            'flags it as token to delete
                gpcToDeleteTokens.Add mxDShpTypeToken.TokenID, asCommonTypes(i)
            End If
            sTypeTokenID = vbNullString
            Err.Clear
            On Error GoTo ErrH:
        Next
        
    Next
    End If

'---- Sector labels ticked again : their type is common - it always exists, the D00 slot is reserved
'     (mxDataShapeTypes>AddDataShapeType) - so the passes above left it IsNew = False.
'     Resets IsNew for sector labels, deciding on the map's state : drawable, and no sector label on the map.
    If mxPrntMp.AreSectorLabelsDrawn Then
        bSctLblsDrawn = False
        For Each mxDShp In ciDataShapes
            If Me.MapIDsHandler.IsType(mxDShp.DataShapeTypeTokenID, peSector, peLabel) Then bSctLblsDrawn = True: Exit For
        Next
        If Not bSctLblsDrawn Then
            For Each mxDShpType In mxPrntMp.DataShapeTypes
                If Me.MapIDsHandler.IsType(mxDShpType.InstanceUID, peSector, peLabel) And mxDShpType.IsDrawable Then
                    mxDShpType.IsNew = True
                    For Each mxDShpTypeToken In mxDShpType.Tokens
                        mxDShpTypeToken.IsNew = True
                    Next
                    bNewDShapesToDraw = True
                End If
            Next
        End If
    End If

    
'---- Identifies if there is some preexisting types with different ChartType : implements asTypesWithNewChartType using asCommonTypes
    n = 0
    If Not fmodArraysFunctions.IsArrayEmpty(asCommonTypes) Then
    For i = LBound(asCommonTypes, 1) To UBound(asCommonTypes, 1)
        If mxPrntMp.DataShapeTypes(asCommonTypes(i)).BuiltInShapeType <> _
                mxPrntMp.DataShapeTypesBackup(asCommonTypes(i)).BuiltInShapeType Then
            If Not fmodArraysFunctions.IsArrayEmpty(asTypesWithNewChartType) Then
                fmodArraysFunctions.Redim2DDim1 asTypesWithNewChartType, 1
              Else
                ReDim asTypesWithNewChartType(0 To 0, 0 To 2)
            End If
            asTypesWithNewChartType(n, 0) = asCommonTypes(i)
            asTypesWithNewChartType(n, 1) = mxPrntMp.DataShapeTypes(asCommonTypes(i)).BuiltInShapeType
            n = n + 1
        End If
    Next i
    End If


'---- One pass over DataShapes : indexes them by their trailing (container) token, so that the sections
'     below read each COM name once. Suffix tokens have a fixed width and position (SetSuffix) : "name
'     ends with X" is equivalent to "trailing token = X"
    Set dctShapesBySuffix = New gpcDictionary
    For Each mxDShp In mxPrntMp.DataShapes
        sShapeSuffix = Me.MapIDsHandler.GetDataShapeTypeTokenID(mxDShp.BuiltInShapeObj.Name)
        If Not dctShapesBySuffix.Exists(sShapeSuffix) Then Set dctShapesBySuffix(sShapeSuffix) = New Collection
        dctShapesBySuffix(sShapeSuffix).Add mxDShp
    Next


'---- Modifies DataShapes
    
    '-- Deletes DataShapes ...
    '... if DataShapeTypes are deleted using asToDeleteTypes
    If Not fmodArraysFunctions.IsArrayEmpty(asToDeleteTypes) Then
        For i = LBound(asToDeleteTypes, 1) To UBound(asToDeleteTypes, 1)
            'N.B: the index snapshot is safe here : deleted types are disjoint from the
            '     common types the later sections look up
            For Each mxDShpTypeToken In mxPrntMp.DataShapeTypesBackup(asToDeleteTypes(i)).Tokens
                '-- the type's shapes, collected for one batch below, every deleted type together
                '   (Me>DeleteDataShapesBatch) : a chart carries its container token, a standalone label
                '   its data token - a type of labels has no container
                If dctShapesBySuffix.Exists(mxDShpTypeToken.TokenID) Then
                    If dctToDelete Is Nothing Then Set dctToDelete = New gpcDictionary
                    For Each mxDShp In dctShapesBySuffix(mxDShpTypeToken.TokenID)
                        dctToDelete(mxDShp.ShapeUID) = True
                    Next
                End If
                '-- Purges the orphaned attribute rows token by token : the shapes' rows (the container token)
                '   and their series labels' rows (the data tokens). By type part, a deleted series would
                '   empty the rows of another series of the same chart family
                mxPrntMp.MapShapes.RemoveTokenFromMapShapesAttributesTable mxDShpTypeToken.TokenID
            Next mxDShpTypeToken
        Next i
    End If

    '... if DataShapeTypeTokens are deleted using gpcToDeleteTokens
    If gpcToDeleteTokens.Count > 0 Then
        'N.B: Pie charts hold one series whose points are the data : a removed token is a point,
        '     never a series, so ModifySeriesFormula must be used for modifying cahrt, not DeleteSeriesFromChart.
        Dim mxSeries    As mxDataSeries
        Dim sSeriesUID  As String
        Dim bIsPie      As Boolean
        For i = 1 To gpcToDeleteTokens.Count
            ' for each DataShapes containing token to delete
            sTypeID = gpcToDeleteTokens.GetByIndex(i) 'typeID
            sSuffix = mxPrntMp.DataShapeTypes(sTypeID).GetContainerTokenID
            bIsPie = Me.MapIDsHandler.IsMxChartType(sTypeID, pePie)
            If Len(sSuffix) = 0 Then
            '- no container : standalone labels, one shape per sector and token - the token's shapes
            '  join the batch below
                sTokenID = gpcToDeleteTokens.GetKey(i)
                If dctShapesBySuffix.Exists(sTokenID) Then
                    If dctToDelete Is Nothing Then Set dctToDelete = New gpcDictionary
                    For Each mxDShp In dctShapesBySuffix(sTokenID)
                        dctToDelete(mxDShp.ShapeUID) = True
                    Next
                End If
            ElseIf dctShapesBySuffix.Exists(sSuffix) Then
                For Each mxDShp In dctShapesBySuffix(sSuffix)
                    If bIsPie Then
                    '- one series, keyed by the container token : rewriting its formula drops
                    '  the point. Read by For Each, the only enumeration this collection proves
                        sSeriesUID = vbNullString
                        For Each mxSeries In mxDShp.DataChart.DataSeriesCollection
                            sSeriesUID = mxSeries.InstanceUID
                            Exit For
                        Next
                        If Len(sSeriesUID) > 0 Then mxDShp.DataChart.ModifySeriesFormula sSeriesUID
                    Else
                    '- one series per data : the token is a series
                        mxDShp.DataChart.DeleteSeriesFromChart gpcToDeleteTokens.GetKey(i) 'tokenID
                    End If
                Next
            End If
            '- Purges the series labels' rows of the deleted series (or the labels' rows of the deleted
            '  token). A pie keeps its one series, named after its container : nothing of it is orphaned
            If Not bIsPie Then mxPrntMp.MapShapes.RemoveTokenFromMapShapesAttributesTable gpcToDeleteTokens.GetKey(i)
        Next
    End If

    '-- ... in one batch : one shape at a time cost a whole-sheet name scan per shape. A grouped map is
    '   ungrouped first, and regrouped once everything is drawn (below, after Me>DrawDataShapes, which
    '   then finds the map ungrouped and leaves the grouping to us)
    If Not dctToDelete Is Nothing Then
        bMpGrpd = mxPrntMp.Grouped
        If bMpGrpd Then mxPrntMp.MapFormatter.UnGroupShapes
        DeleteDataShapesBatch dctToDelete
    End If

    '-- The legends of a deleted type or token go with its shapes : left until the reconcile of
    '   mxMap>ApplyDataToMap, they would make its first Layout raise (the legends stay out of the group)
    mxPrntMp.LegendShapes.DeleteOrphanItems
    
    '-- Modifies ChartType of each modified type using asTypesWithNewChartType
    If Not fmodArraysFunctions.IsArrayEmpty(asTypesWithNewChartType) Then
    For i = LBound(asTypesWithNewChartType, 1) To UBound(asTypesWithNewChartType, 1)
        sSuffix = mxPrntMp.DataShapeTypes(asTypesWithNewChartType(i, 0)).GetContainerTokenID
        If dctShapesBySuffix.Exists(sSuffix) Then
            For Each mxDShp In dctShapesBySuffix(sSuffix)
                mxDShp.DataChart.ModifyChartType asTypesWithNewChartType(i, 1)
            Next
        End If
    Next
    End If

    '-- Modifies tokens values if updated for each token existing both in DataShapeTypesBackup and DataShapeTypes using gpcCommonTokens
    If gpcCommonTokens.Count > 0 Then
        For j = 1 To gpcCommonTokens.Count
            'if DataColumnIndex is not identical identical for this token in both DataShapeTypesBackup and DataShapeTypes...
            sTypeID = gpcCommonTokens.GetByIndex(j) 'typeID
            sTokenID = gpcCommonTokens.GetKey(j)
            iColumnIndex1 = mxPrntMp.DataShapeTypes(sTypeID).Tokens(sTokenID).DataColumnIndexInSource
            iColumnIndex2 = mxPrntMp.DataShapeTypesBackup(sTypeID).Tokens(sTokenID).DataColumnIndexInSource
            If iColumnIndex1 <> iColumnIndex2 Then
                'then update charts
                sSuffix = mxPrntMp.DataShapeTypes(sTypeID).GetContainerTokenID
                If dctShapesBySuffix.Exists(sSuffix) Then
                For Each mxDShp In dctShapesBySuffix(sSuffix)
                    With mxDShp
                        .Visible = True 'through the model : its visibility cache follows (mxMapShape>Visible)
                        Dim mxDSrsToMod As mxDataSeries
                        For Each mxDSrsToMod In .DataChart.DataSeriesCollection
                            If Me.MapIDsHandler.HasIDDataShapeTypeTokenID(mxDSrsToMod.InstanceUID, sTokenID) Then
                                .DataChart.ModifySeriesFormula mxDSrsToMod.InstanceUID
                                Exit For
                            End If
                        Next
                    End With
                Next
                End If
            End If
        Next
    End If

    '-- Modifies DataShapes adding series (using .IsNew flag of DataTypeTokens) using asTypesWithNewTokens
    If Not fmodArraysFunctions.IsArrayEmpty(asTypesWithNewTokens) Then
    For i = LBound(asTypesWithNewTokens, 1) To UBound(asTypesWithNewTokens, 1)
        Set mxDShpType = mxPrntMp.DataShapeTypes(asTypesWithNewTokens(i))
        sSuffix = mxDShpType.GetContainerTokenID
        If Me.ParentMap.DataShapeTypes.GetDShapeTypeFromXlChartType(mxDShpType.Tokens(1).ShapeType) = peOBJ_MTYPES_DSHPTYP_PIECHART Then
            If dctShapesBySuffix.Exists(sSuffix) Then
            For Each mxDShp In dctShapesBySuffix(sSuffix)
                    With mxDShp.DataChart
                    '- Adds series
                    .AddSeriesToModifiedChart mxDShpType.Tokens(1)
                    '- Sets default chart format
                    .SetChartDefaultFormatting
                    '- Adds DataLabels with default formatting
                    For j = 1 To .Chart.FullSeriesCollection.Count
                        .SetSeriesDataLabelsVisible True, .Chart.FullSeriesCollection(j).Name, True
                    Next
                    End With
            Next
            End If
        Else
        For Each mxDShpTypeToken In mxDShpType.Tokens
            If mxDShpTypeToken.IsNew Then
                If dctShapesBySuffix.Exists(sSuffix) Then
                For Each mxDShp In dctShapesBySuffix(sSuffix)
                    With mxDShp.DataChart
                    If mxDShpTypeToken.IsUsedForCalculations Then
                    '- Adds series
                    .AddSeriesToModifiedChart mxDShpTypeToken
                    '- Sets default chart format
                    .SetChartDefaultFormatting
                    '- Adds DataLabels with default formatting
                    For j = 1 To .Chart.FullSeriesCollection.Count
                        .SetSeriesDataLabelsVisible True, .Chart.FullSeriesCollection(j).Name, True
                    Next
                    End If
                    End With
                Next
                End If
            End If
        Next
        End If
    Next i
    End If

    '-- The circle charts that gained a bubble : their layout widened their frame (mxDataChart>LayoutBubbleChart,
    '   through SetChartDefaultFormatting above) - back on their anchors
    If Not fmodArraysFunctions.IsArrayEmpty(asTypesWithNewTokens) Then
        Set oGeoTransform = New mxGeoSheetTransform
        Set oGeoTransform.Parent = mxPrntMp
        mxPrntMp.MapShapes.MapShapesEventsWatch.SuspendWatching
        For i = LBound(asTypesWithNewTokens, 1) To UBound(asTypesWithNewTokens, 1)
            Set mxDShpType = mxPrntMp.DataShapeTypes(asTypesWithNewTokens(i))
            If mxPrntMp.DataShapeTypes.GetDShapeTypeFromXlChartType(mxDShpType.Tokens(1).ShapeType) = peOBJ_MTYPES_DSHPTYP_CCLCHART Then
                sSuffix = mxDShpType.GetContainerTokenID
                If dctShapesBySuffix.Exists(sSuffix) Then
                    For Each mxDShp In dctShapesBySuffix(sSuffix)
                        If mxDShp.BuiltInShapeObj.HasChart Then mxDShp.SetPosition oGeoTransform
                    Next
                End If
            End If
        Next i
        mxPrntMp.MapShapes.MapShapesEventsWatch.ResumeWatching
    End If
    
    '-- Creates new DataShapes using .IsNew flag of DataTypes
    If bNewDShapesToDraw Then DrawDataShapes
    If bMpGrpd Then mxPrntMp.MapFormatter.GroupShapes        'ungrouped above for the batch deletion


'---- Resets .IsNew property of all DShapeTypes and DShpaeTypeToken to True
'     as some were modified to False during procedure
    For Each mxDShpType In mxPrntMp.DataShapeTypes
        mxDShpType.IsNew = True
        For Each mxDShpTypeToken In mxDShpType.Tokens
            mxDShpTypeToken.IsNew = True
        Next
    Next

    
'---- Adds DataShapes to Map>MapShapes
    mxPrntMp.MapShapes.Update

    
    Exit Sub

ErrH:
    'TOIMPROVE(feat.): use an undo here?
    'Worksheets(strFeuilleNouvelle).Visible = True
    'Worksheets(strFeuilleOriginale).Delete
    'Worksheets(strFeuilleNouvelle).Name = strFeuilleOriginale
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataShapes.ModifyDataShapes", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Deletes a set of data shapes in one batch : the items released while their shapes
'                   still live, then the shapes removed by sheet index in one Shapes.Range call
'-- Prerequisites : the map is ungrouped - the caller ungroups and regroups : grouped shapes are not
'                   top-level, the index pass would not see them
'-- Invoked       : Me>DeleteSectorLabelDataShapes, >ModifyDataShapes
'-- Args          : dctUIDs - the data shapes' InstanceUIDs as keys (= their shape names, Me>AddDataShape)
'----------------------------------------------------------
Private Sub DeleteDataShapesBatch(ByVal dctUIDs As gpcDictionary)

    On Error GoTo ErrH:

Dim oShp            As Shape
Dim avIdx()         As Variant
Dim vUID            As Variant
Dim bScreenUpd      As Boolean
Dim bWasWatching    As Boolean
Dim i               As Long, n As Long

    If dctUIDs.Count = 0 Then Exit Sub

    bScreenUpd = Application.ScreenUpdating
    Application.ScreenUpdating = False
    ThisWorkbook.Maps.ShowOperationMessage _
        ThisWorkbook.Maps.MapsLocalizer.GetText("UFM_UFPRGSBR_MSG_TEXT_DELETINGINPROGRESS")

    With Me.ParentMap.MapShapes.MapShapesEventsWatch
        bWasWatching = .IsWatching
        If bWasWatching Then .StopWatching 'Stops the watch while the shapes are still live
    End With

'---- The sheet indexes of the shapes, in one pass : Shapes(name) and Shapes.Range(names) scan the
'     whole sheet per name (benched 8,3 s against 0,82 s by index, mxMapFormatter>ScaleMap)
    ReDim avIdx(1 To dctUIDs.Count)
    For Each oShp In Me.ParentMap.MapSheet.Shapes
        i = i + 1
        If dctUIDs.Exists(oShp.Name) Then
            n = n + 1
            avIdx(n) = i
        End If
    Next oShp

'---- The model first, while the shapes live : the items and their references go
    For Each vUID In dctUIDs.Keys
        RemoveItemFromCollection CStr(vUID)
    Next

'---- Then the shapes, in one call
    If n > 0 Then
        ReDim Preserve avIdx(1 To n)
        Me.ParentMap.MapSheet.Shapes.Range(avIdx).Delete
    End If
    Me.ParentMap.MapShapes.Update

    If bWasWatching Then Me.ParentMap.MapShapes.MapShapesEventsWatch.StartWatching Me.ParentMap.MapSheet
    ThisWorkbook.Maps.CloseOperationMessage
    Application.ScreenUpdating = bScreenUpd

    Exit Sub

ErrH:
    Dim lErrN As Long, sErrSrc As String, sErrDesc As String, lErrLine As Long
    lErrN = Err.Number: sErrSrc = Err.Source: sErrDesc = Err.Description: lErrLine = Erl
    On Error Resume Next
    If bWasWatching Then
        If Not Me.ParentMap.MapShapes.MapShapesEventsWatch.IsWatching Then _
            Me.ParentMap.MapShapes.MapShapesEventsWatch.StartWatching Me.ParentMap.MapSheet
    End If
    ThisWorkbook.Maps.CloseOperationMessage
    Application.ScreenUpdating = bScreenUpd
    On Error GoTo 0
    fmodErrors_RaiseError lErrN, sErrSrc, "mxDataShapes.DeleteDataShapesBatch", sErrDesc, lErrLine

End Sub

'----------------------------------------------------------
'-- Purpose       : Whether a chart of the same type as a given chart is hidden, on any level
'-- Prerequisites : oChartParentShape is a data shape of the map
'-- Invoked       : Me>ModifyDataShapesChartType ; mmodCustomMenus>RCbCustomizedChangeChartType ;
'                   mmodCustomRibbon>RCbMyChartChangeTypeButtonOnAction
'-- Args          : oChartParentShape - the chart's shape
'-- Returns       : True when one at least is hidden
'-- N.B           : a hidden chart's labels are read from the attributes table, where a new type's
'                   labels have no row yet : a type change met with a hidden chart failed halfway,
'                   the old type already removed
'----------------------------------------------------------
Public Function HasHiddenChartsOfType(ByVal oChartParentShape As Shape) As Boolean

    On Error GoTo ErrH:

Dim mxDShp              As Variant 'mxDataShape
Dim sTypeInstanceUID    As String

    With Me.Parent
    sTypeInstanceUID = .DataShapeTypes.DataShapeTypeTokenTypeIDs(.DataShapes(oChartParentShape.Name).DataShapeTypeTokenID)
    For Each mxDShp In ciDataShapes
        If .DataShapeTypes.DataShapeTypeTokenTypeIDs(mxDShp.DataShapeTypeTokenID) = sTypeInstanceUID Then
            If Not mxDShp.Visible Then
                HasHiddenChartsOfType = True
                Exit Function
            End If
        End If
    Next
    End With

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataShapes.HasHiddenChartsOfType", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Whether a chart of a type is shown, on any level
'-- Prerequisites : none
'-- Invoked       : mxUfCtrlEventsHFormatting2>ShpVisb_Click
'-- Args          : sTypeInstanceUID - the DataShapeType InstanceUID
'-- Returns       : True when one at least is shown
'-- N.B           : the twin of Me>HasHiddenChartsOfType, by type. A type's legend is shared by every
'                   level : it is hidden only once no chart of the type is shown
'----------------------------------------------------------
Public Function HasVisibleChartsOfType(ByVal sTypeInstanceUID As String) As Boolean

    On Error GoTo ErrH:

Dim mxDShp As Variant 'mxDataShape

    With Me.Parent
    For Each mxDShp In ciDataShapes
        If .DataShapeTypes.DataShapeTypeTokenTypeIDs(mxDShp.DataShapeTypeTokenID) = sTypeInstanceUID Then
            If mxDShp.Visible Then
                HasVisibleChartsOfType = True
                Exit Function
            End If
        End If
    Next
    End With

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataShapes.HasVisibleChartsOfType", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : modifies chart type of a given chart
'-- Prerequisites : existing mxMap
'-- Invoked       : mmodCustomMenus>RCbCustomizedChangeChartType ;
'                   mmodCustomRibbon>RCbMyChartChangeTypeButtonOnAction
'-- Args          : new xlChartType, chart parent shape
'-- N.B           : the caller refuses the change while a chart of the type is hidden, before the
'                   chart-type dialog (Me>HasHiddenChartsOfType) ; it is asserted here before anything is
'                   modified
'-- N.B           : across families the chart's series are made again : each new chart takes over what the
'                   old one had (Me>CaptureCarriedChart, >ApplyCarriedChart), and the form's saved
'                   controls of those attributes follow (Me>CarriedControlFunctions). What one family
'                   alone has (label position, bubble scale, width, gap and height of the bars) goes back
'                   to the new type's defaults
'----------------------------------------------------------
Public Sub ModifyDataShapesChartType( _
    ByVal exlChtType As XlChartType, _
    ByRef oChartParentShape As Shape)

    On Error GoTo ErrH:

Dim oShp                As Shape
Dim cOldTokenIDs        As New Collection
Dim mxDShpType          As mxDataShapeType
Dim mxOldTkn            As mxDataShapeTypeToken, mxNewTkn As mxDataShapeTypeToken
Dim mxDShpTypeToken     As mxDataShapeTypeToken
Dim mxDShp              As Variant 'mxDataShape
Dim mxNewDShp           As Variant
Dim vOldTokenID         As Variant
Dim mxDSrs              As mxDataSeries
Dim sOldTypeInstanceUID As String, sNewTypeInstanceUID As String, sDShpTypeInstanceUID As String
Dim sOldTypeID          As String, sNewTypeID As String
Dim exlOldChartType     As XlChartType
Dim eOldDShpType        As peOBJ_MTYPES_DSHPTYPS, eNewDShpType As peOBJ_MTYPES_DSHPTYPS
Dim bFamilyChanged      As Boolean
Dim dctTokenRenames     As gpcDictionary            'old token -> new token
Dim actCarried()        As ctCarriedChart
Dim lCarried            As Long
Dim dctCarriedIndex     As gpcDictionary            'new chart UID -> its index in actCarried
Dim vUID                As Variant
Dim dblCentreDX         As Double, dblCentreDY As Double
Dim oGeoTransform       As mxGeoSheetTransform
Dim bSuspended          As Boolean
Dim i                   As Long


    Set dctTokenRenames = New gpcDictionary
    Set dctCarriedIndex = New gpcDictionary

    With Me.Parent


'---- Sets old and new type ID
    sOldTypeID = Me.MapIDsHandler.GetDataShapeTypeFromID(oChartParentShape.Name)
    sNewTypeID = Me.ParentMap.DataShapeTypes.GetMapShapeTypeFromXlShapeType(exlChtType)
    sOldTypeInstanceUID = .DataShapeTypes.DataShapeTypeTokenTypeIDs(.DataShapes(oChartParentShape.Name).DataShapeTypeTokenID)
    sNewTypeInstanceUID = Replace(sOldTypeInstanceUID, sOldTypeID, sNewTypeID)

    exlOldChartType = .DataShapeTypes(sOldTypeInstanceUID).Tokens(1).ShapeType
    eOldDShpType = Me.ParentMap.DataShapeTypes.GetDShapeTypeFromXlChartType(exlOldChartType)
    eNewDShpType = Me.ParentMap.DataShapeTypes.GetDShapeTypeFromXlChartType(exlChtType)
    bFamilyChanged = (eOldDShpType <> eNewDShpType)

'---- Contract : the caller has refused the change while a chart of the type is hidden, before the
'     chart-type dialog (Me>HasHiddenChartsOfType). Asserted before anything is modified : a hidden
'     chart's labels have no row yet for the new type, and the change would fail halfway
    If HasHiddenChartsOfType(oChartParentShape) Then _
        Err.Raise peERR_ERRHDL_CODENBR_UNEXPECTEDACTION, "mxDataShapes.ModifyDataShapesChartType", _
                  "A chart of the type is hidden : the caller must refuse the change first"


'---- Modifies DataShapeTypes
    'if chart type only was modified
    If sOldTypeID = sNewTypeID Then
        Set mxDShpType = .DataShapeTypes(sOldTypeInstanceUID)
        With mxDShpType
            .BuiltInShapeType = exlChtType
            For Each mxOldTkn In .Tokens
                mxOldTkn.ShapeType = exlChtType
            Next
        End With
    Else
    'if chart type and DataShapeType were modified
    '-- Adds the new type with all tokens
        Set mxDShpType = .DataShapeTypes.AddDataShapeType(sNewTypeInstanceUID, exlChtType)
        With .DataShapeTypes(sOldTypeInstanceUID)
            For Each mxOldTkn In .Tokens
                Set mxNewTkn = mxDShpType.AddToken(Replace(mxOldTkn.TokenID, sOldTypeID, sNewTypeID))
                'N.B. : .Parent and .TokenID are defined in mxDataShapeType.AddToken
                Set mxNewTkn.ParentMap = mxOldTkn.ParentMap
                mxNewTkn.DataColumnIndexInSource = mxOldTkn.DataColumnIndexInSource
                mxNewTkn.DataLabel = mxOldTkn.DataLabel
                mxNewTkn.IsNew = True
                mxNewTkn.IsUsedForCalculations = mxOldTkn.IsUsedForCalculations
                mxNewTkn.MapObjectType = mxOldTkn.MapObjectType
                mxNewTkn.SerialID = mxOldTkn.SerialID
                mxNewTkn.SerialNumber = mxOldTkn.SerialNumber
                mxNewTkn.ShapeType = exlChtType
                mxNewTkn.TypeID = Me.Parent.DataShapeTypes(sNewTypeInstanceUID).InstanceUID
                'Adds new token to DataShapeTypeTokenTypeIDs. Old tokens are removed at the end of procedure
                Me.Parent.DataShapeTypes.DataShapeTypeTokenTypeIDs.Add mxNewTkn.TokenID, sNewTypeInstanceUID
                'Renames the token's data list (a container token has none) : token by token, as the type
                ' part (e.g. _barCht) is shared by every series of one chart family, and a rename by type
                ' part renamed the lists of the other series too
                If Me.Parent.Data.ContainsList(mxOldTkn.TokenID) Then _
                    Me.Parent.Data.RenameList mxOldTkn.TokenID, mxNewTkn.TokenID
                'Keeps the old token for the attributes purge : the old type is removed just below
                cOldTokenIDs.Add mxOldTkn.TokenID
                'And the rename, for what follows the token : data, labels, positions, the form's controls
                dctTokenRenames(mxOldTkn.TokenID) = mxNewTkn.TokenID
            Next
        End With
    '-- Deletes the old type
        .DataShapeTypes.Remove sOldTypeInstanceUID
    End If

    End With


'---- Updates ufDataChoice array
    Dim avTmp()
    Dim sCtrlName As String, sChtLabel As String
    Dim sOldDStypeSerlNmbr As String
    avTmp = Me.ParentMap.Parent.MapsChartTypes.GetChartTypesLabelsArray
    For i = LBound(avTmp) To UBound(avTmp)
        If avTmp(i) = exlChtType Then
            sChtLabel = avTmp(i - 1) 'N.B: GetChartTypesLabelsArray gives a label/type pairs array => if i=type then i-1 = label
            Exit For
        End If
    Next
    '-1 because any DataShapeType's serial number other than colors' or sector labels' begins at T02
    ' whereas first CmbBox for a chart type is always C01
    sOldDStypeSerlNmbr = Me.MapIDsHandler.MakeTwoDigitsSerial( _
        Val(Me.MapIDsHandler.GetIDSerialNumber(sOldTypeInstanceUID)) - 1)
    sCtrlName = Me.MapIDsHandler.SetControlName( _
        peCmbBox, peChrtTyp, peAllLevels, peSeries, peNone, peContainerObjType, sOldDStypeSerlNmbr)  'CmbBox_ChrtTyp_A_series_Cxx
    Me.ParentMap.MapBackupSheet.UpdateUfControlsTableUfDChoice sCtrlName, True, sChtLabel, True, exlChtType


'---- Updates GroupCalcSettings and saves Data to sheet
    With Me.ParentMap
    If .AreGroupsDefined Then
        .SectorsGroups.SyncCalcSettings
        .SectorsGroups.CalculateAllValues
        .MapBackupSheet.SaveTableGrpCalcSettings
        .Data.SaveToSheet
    End If
    End With


'---- Modifies DataShapes
    For Each mxDShp In ciDataShapes

        With mxDShp

        If Me.Parent.DataShapeTypes.DataShapeTypeTokenTypeIDs(mxDShp.DataShapeTypeTokenID) = sOldTypeInstanceUID Then


        '--- Case ChartType and DataShapeType have changed
            If bFamilyChanged Then

            '-- changes built-in shape name
                mxDShp.BuiltInShapeObj.Name = Replace(mxDShp.BuiltInShapeObj.Name, sOldTypeID, sNewTypeID)

            '-- Adds new DataShape except for label shape type
                Set oShp = Me.ParentMap.MapSheet.Shapes(.BuiltInShapeObj.Name)

                If oShp.HasChart Then

                '- What the new chart takes over, read while the old one still holds its series (Me>CaptureCarriedChart)
                    lCarried = lCarried + 1
                    ReDim Preserve actCarried(1 To lCarried)
                    CaptureCarriedChart mxDShp, dctTokenRenames, actCarried(lCarried)

                    Set mxNewDShp = CreateNewDataShape(exlChtType)
                    AddDataShape oShp, mxNewDShp
                '- The converted chart keeps its shape : back to the default frame of its type; a circle chart then takes
                '  its own width (mxDataChart>LayoutBubbleChart). Only here : a chart that only gains a series keeps the size it was given
                    mxNewDShp.Width = Me.DataShapesFormatter.DEFAULTFRAMEWIDTH
                    mxNewDShp.Height = Me.DataShapesFormatter.GetDefaultFrameHeight(exlChtType)
                '- Deletes Series and clears DataSeriesCollection
                    With mxNewDShp.DataChart
                    For i = .Chart.FullSeriesCollection.Count To 1 Step -1
                        .Chart.FullSeriesCollection(i).Delete
                    Next
                    '.DataSeriesCollection.Clear
                '- Modifies chart types
                    .Chart.ChartType = exlChtType
'- The new type's own style : a chart keeps its style through a type change, and a circle chart
'  turned pie would keep the 25 % transparent fills of the bubbles
                    .Chart.ChartStyle = Me.ParentMap.Parent.MapsChartTypes.GetDefaultChartStyle(exlChtType)
                '- Adds new series
                    'piecharts
                    If eNewDShpType = peOBJ_MTYPES_DSHPTYP_PIECHART Then
                        .AddSeriesToModifiedChart Me.Parent.DataShapeTypes(sNewTypeInstanceUID).Tokens(1)
                    'other kind of charts
                    Else
                        For Each mxDShpTypeToken In Me.Parent.DataShapeTypes(sNewTypeInstanceUID).Tokens
                            If Me.MapIDsHandler.GetDataShapeTypeFromID(mxDShpTypeToken.TokenID) = sNewTypeID _
                              And mxDShpTypeToken.IsUsedForCalculations Then
                                .AddSeriesToModifiedChart mxDShpTypeToken
                            End If
                        Next
                    End If
                    'Gets around a bug : when drawing 3D bubbles, procedure only draws normal bubbles
                    If exlChtType = xlBubble3DEffect Then
                        .ModifyChartType xlBubble3DEffect
                        For Each mxDSrs In .DataSeriesCollection
                            .ModifySeriesFormula mxDSrs.InstanceUID
                        Next
                    End If
                '- Formats chart
                    .SetChartDefaultFormatting
                '- Adds DataLabels with default formatting
                    For i = 1 To .Chart.FullSeriesCollection.Count
                        .SetSeriesDataLabelsVisible True, .Chart.FullSeriesCollection(i).Name, True
                    Next
                    End With
                '- What the old chart had, given to the new one (Me>ApplyCarriedChart) ; laid out and placed after the loop
                    ApplyCarriedChart mxNewDShp, actCarried(lCarried), eOldDShpType, eNewDShpType, dctTokenRenames
                    dctCarriedIndex(mxNewDShp.InstanceUID) = lCarried

                Else 'N.B: for label shape type

            '-- Adds new DataShape for label shape type
                    Set mxNewDShp = CreateNewDataShape(oShp.AutoShapeType)
                    AddDataShape oShp, mxNewDShp
                End If

            '-- Removes previous DataShape from DataShapes collection
                Me.RemoveItemFromCollection mxDShp.InstanceUID
                Set mxDShp = Nothing

        '--- Case ChartType has changed but DataShapeType is the same
            Else

                With mxDShp.DataChart

            '-- Changes the chart type only : the series are kept, so their points and labels keep
            '   their formatting. Deleting and re-adding the series would reset both to defaults,
            '   and the points' fill is stored nowhere else
                .ModifyChartType exlChtType
                'Gets around a bug : when drawing 3D bubbles, procedure only draws normal bubbles
                If exlChtType = xlBubble3DEffect Then
                    For Each mxDSrs In .DataSeriesCollection
                        .ModifySeriesFormula mxDSrs.InstanceUID
                    Next
                End If

                End With 'mxDShp.DataChart
            End If

        End If

        End With 'mxDShp

    Next


'---- Updates DataShapeTypes>DataShapeTypeTokenTypeIDs
    If Not sOldTypeID = sNewTypeID Then

        With Me.Parent.DataShapeTypes.DataShapeTypeTokenTypeIDs
        .RemoveAll
        For Each mxDShpType In Me.Parent.DataShapeTypes
            For Each mxNewTkn In mxDShpType.Tokens
                .Add mxNewTkn.TokenID, mxDShpType.InstanceUID
            Next
        Next
        End With

    End If


    With Me.ParentMap


    Set oGeoTransform = New mxGeoSheetTransform
    Set oGeoTransform.Parent = Me.ParentMap
    .MapShapes.MapShapesEventsWatch.SuspendWatching
    bSuspended = True

    If bFamilyChanged Then
'---- The new charts : laid out again - the title over what it names (Me>ApplyCarriedChart made it again), a
'     circle chart's width (mxDataChart>LayoutBubbleChart) -, then put back : on their reference when they have
'     a position, else their anchor point where the old chart had it
        For Each vUID In dctCarriedIndex.Keys
            Set mxDShp = ciDataShapes(vUID)
            mxDShp.DataChart.ApplyCommonScale
            If mxDShp.PositionP = Me.DataShapesFormatter.DEFAULTDSHAPEPOSITION Then
                mxDShp.DataChart.GetAnchorOffset dblCentreDX, dblCentreDY
                mxDShp.Left = actCarried(dctCarriedIndex(vUID)).dblAnchorX - dblCentreDX
                mxDShp.top = actCarried(dctCarriedIndex(vUID)).dblAnchorY - dblCentreDY
            Else
                mxDShp.SetPosition oGeoTransform
            End If
        Next
'---- The shapes positioned on a chart of the old type : their reference now bears the new token
        For Each mxDShp In ciDataShapes
            If dctTokenRenames.Exists(mxDShp.PositionP) Then
                mxDShp.PositionP = dctTokenRenames(mxDShp.PositionP)
                mxDShp.SetPosition oGeoTransform
            End If
        Next
    ElseIf eNewDShpType = peOBJ_MTYPES_DSHPTYP_CCLCHART Then
'---- The circle charts of the type : laid out again (a 3D switch may reset the layout - mxDataChart>LayoutBubbleChart
'     through ApplyCommonScale), then back on their anchors
        For Each mxDShp In ciDataShapes
            If mxDShp.BuiltInShapeObj.HasChart Then
            If .DataShapeTypes.DataShapeTypeTokenTypeIDs(mxDShp.DataShapeTypeTokenID) = sNewTypeInstanceUID Then
                mxDShp.DataChart.ApplyCommonScale
                mxDShp.SetPosition oGeoTransform
            End If
            End If
        Next
    End If

    .MapShapes.MapShapesEventsWatch.ResumeWatching False      'no geometry reseed : the full StopWatching / StartWatching below does it
    bSuspended = False


'---- Saves DataShapeTypes
    .DataShapeTypes.SaveToSheet


'---- Saves MapShape objects attributes table : updates MapShapes>MapShapesAttributesTable
    If bFamilyChanged Then
        For Each vOldTokenID In cOldTokenIDs
            .MapShapes.RemoveTokenFromMapShapesAttributesTable CStr(vOldTokenID)
        Next
        'Reconciles ufFormatting2 controls : the controls of the attributes the new charts took over follow their
        ' token (Me>CarriedControlFunctions) ; the old type's other controls are dropped, the new type gets the form's defaults
        If .MapBackupSheet.UfFormattingSaved >= 1 Then
            .MapBackupSheet.RenameUfFrmtngControlsOfTokens dctTokenRenames, CarriedControlFunctions(eOldDShpType, eNewDShpType)
            .MapBackupSheet.UpdateArrayUfFrmtngAfterDShpTypesModification
        End If
    End If
    .MapBackupSheet.DeleteTableMapShapesAttributes
    .MapShapes.SaveMapShapesAttributesTable


'---- Rebuilds legends : the chart type changed, the graduated/composition swatch must follow
    .LegendShapes.UpdateAllLegendTypes


'---- Resets dictionaries in MapShapesEventsWatch as MapShape objects names may have changed
    .MapShapes.MapShapesEventsWatch.StopWatching
    .MapShapes.MapShapesEventsWatch.StartWatching Me.ParentMap.MapSheet


'---- Updates Mapshapes
    .MapShapes.Update

    End With

    Exit Sub

ErrH:
    Dim lErrN As Long, sErrSrc As String, sErrDesc As String, lErrLine As Long
    lErrN = Err.Number: sErrSrc = Err.Source: sErrDesc = Err.Description: lErrLine = Erl
    On Error Resume Next
    If bSuspended Then Me.ParentMap.MapShapes.MapShapesEventsWatch.ResumeWatching
    On Error GoTo 0
    fmodErrors_RaiseError lErrN, sErrSrc, "mxDataShapes.ModifyDataShapesChartType", sErrDesc, lErrLine

End Sub

'----------------------------------------------------------
'-- Purpose       : Reads, on a chart about to change family, what its new chart takes over : positioning,
'                   anchor point, title, and for each data its fill and its data label
'-- Prerequisites : the chart still holds its series ; dctTokenRenames holds every token of its type
'-- Invoked       : Me>ModifyDataShapesChartType
'-- Args          : mxOldDShp       - the chart's data shape, old type
'                   dctTokenRenames - old token -> new token
'                   ctCarried       - receives what is read
'-- N.B           : the anchor point is read on the shape : the model's Left / Top are rounded. The
'                   title's fill and line are read on the chart, which alone holds their transparency ; a
'                   negative one means automatic and is taken as none. A fill drawn by the chart style
'                   reads a negative transparency too : it is not taken over, the new type's style draws
'                   it
'-- N.B           : a data label is kept by its UID : its row is read when the new label is made
'                   (Me>CarryDataLabelRow), before the old rows are purged
'----------------------------------------------------------
Private Sub CaptureCarriedChart( _
    ByVal mxOldDShp As Variant, _
    ByVal dctTokenRenames As gpcDictionary, _
    ByRef ctCarried As ctCarriedChart)

    On Error GoTo ErrH:

Dim mxDSrs          As mxDataSeries
Dim mxPt            As mxDataSeriesPoint
Dim dblDX           As Double, dblDY As Double
Dim sglTransparency As Single

    With mxOldDShp

'---- Positioning, and the anchor point where the chart stands now
        ctCarried.sPositionP = .PositionP
        ctCarried.iPositionV = .PositionV
        ctCarried.iPositionH = .PositionH
        ctCarried.iOffsetV = .OffsetV
        ctCarried.iOffsetH = .OffsetH
        .DataChart.GetAnchorOffset dblDX, dblDY
        ctCarried.dblAnchorX = .BuiltInShapeObj.Left + dblDX
        ctCarried.dblAnchorY = .BuiltInShapeObj.top + dblDY

'---- Title : its font from the model, its fill and line from the chart
        ctCarried.bHasTitle = .DataChart.Chart.HasTitle
        If ctCarried.bHasTitle Then
            ctCarried.sglTitleFontSize = .MapShapeText.FontSize
            ctCarried.lTitleFontColor = .MapShapeText.FontColor
            With .DataChart.Chart.ChartTitle.Format
                ctCarried.bTitleFillVisible = CBool(.Fill.Visible)
                ctCarried.lTitleFillColor = .Fill.ForeColor.RGB
                ctCarried.sglTitleFillTransparency = .Fill.Transparency
                If ctCarried.sglTitleFillTransparency < 0 Then ctCarried.sglTitleFillTransparency = 0
                ctCarried.bTitleLineVisible = CBool(.Line.Visible)
                ctCarried.lTitleLineColor = .Line.ForeColor.RGB
                ctCarried.sglTitleLineTransparency = .Line.Transparency
                If ctCarried.sglTitleLineTransparency < 0 Then ctCarried.sglTitleLineTransparency = 0
            End With
        End If

'---- Each data, keyed by its new token : its fill, whether its label shows, and the label's UID
        Set ctCarried.dctData = New gpcDictionary
        For Each mxDSrs In .DataChart.DataSeriesCollection
            For Each mxPt In mxDSrs.MxPoints
                If Not dctTokenRenames.Exists(mxPt.InstanceUID) Then _
                    Err.Raise peERR_ERRHDL_CODENBR_UNEXPECTEDACTION, "mxDataShapes.CaptureCarriedChart", _
                              "No new token for " & mxPt.InstanceUID
                With mxPt.BuiltInObject
                    sglTransparency = .Format.Fill.Transparency
                    ctCarried.dctData(dctTokenRenames(mxPt.InstanceUID)) = Array( _
                        CBool(.Format.Fill.Visible), .Format.Fill.ForeColor.RGB, sglTransparency, _
                        .HasDataLabel, mxDSrs.InstanceUID & "_" & Me.MapIDsHandler.GetSeriesPointSerialNumber(.Name))
                End With
            Next
        Next

    End With

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataShapes.CaptureCarriedChart", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Gives a new chart what its old one had (Me>CaptureCarriedChart) : positioning, title,
'                   each data's fill, each data label's formatting and visibility
'-- Prerequisites : the new chart is complete - series, default formatting, default labels
'                   (Me>ModifyDataShapesChartType) ; the old labels' rows are still in the attributes table
'-- Invoked       : Me>ModifyDataShapesChartType
'-- Args          : mxNewDShp       - the new chart's data shape
'                   ctCarried       - what the old chart had
'                   eOldDShpType    - the family left ; eNewDShpType - the new one
'                   dctTokenRenames - old token -> new token : a position on a chart of the old type follows it
'-- N.B           : the fills come after mxDataChart>SetChartDefaultFormatting, whose VaryByCategories
'                   puts them back to the style ; the color comes first, it turns a fill drawn by the
'                   style into the chart's own
'-- N.B           : the outlines and the label's position are not taken over : each family has its own
'----------------------------------------------------------
Private Sub ApplyCarriedChart( _
    ByVal mxNewDShp As Variant, _
    ByRef ctCarried As ctCarriedChart, _
    ByVal eOldDShpType As peOBJ_MTYPES_DSHPTYPS, _
    ByVal eNewDShpType As peOBJ_MTYPES_DSHPTYPS, _
    ByVal dctTokenRenames As gpcDictionary)

    On Error GoTo ErrH:

Dim mxDSrs      As mxDataSeries
Dim mxPt        As mxDataSeriesPoint
Dim avData      As Variant
Dim sTokenArg   As String

    With mxNewDShp

'---- Positioning, through the properties, which store it (the new data shape got the defaults, Me>AddDataShape)
        If dctTokenRenames.Exists(ctCarried.sPositionP) Then
            .PositionP = dctTokenRenames(ctCarried.sPositionP)
        Else
            .PositionP = ctCarried.sPositionP
        End If
        .PositionV = ctCarried.iPositionV
        .PositionH = ctCarried.iPositionH
        .OffsetV = ctCarried.iOffsetV
        .OffsetH = ctCarried.iOffsetH

'---- Title : made again (mxDataChart>SetChartDefaultFormatting removed it), then its font, fill and line
        If ctCarried.bHasTitle Then
            .DataChart.SetChartTitleVisible True
            .MapShapeText.FontSize = ctCarried.sglTitleFontSize
            .MapShapeText.FontColor = ctCarried.lTitleFontColor
            If ctCarried.bTitleFillVisible Then
                .DataChart.SetChartTitleFill ctCarried.lTitleFillColor, ctCarried.sglTitleFillTransparency
            Else
                .MapShapeText.FillColor = ctCarried.lTitleFillColor
                .MapShapeText.FillVisible = False
            End If
            If ctCarried.bTitleLineVisible Then
                .DataChart.SetChartTitleLine ctCarried.lTitleLineColor, ctCarried.sglTitleLineTransparency
            Else
                .MapShapeText.LineColor = ctCarried.lTitleLineColor
                .MapShapeText.LineVisible = False
            End If
        End If

'---- Each data : its fill, then its label
        For Each mxDSrs In .DataChart.DataSeriesCollection
            For Each mxPt In mxDSrs.MxPoints
                If Not ctCarried.dctData.Exists(mxPt.InstanceUID) Then _
                    Err.Raise peERR_ERRHDL_CODENBR_UNEXPECTEDACTION, "mxDataShapes.ApplyCarriedChart", _
                              "Nothing carried for " & mxPt.InstanceUID
                avData = ctCarried.dctData(mxPt.InstanceUID)
                mxPt.FillColor = avData(1)
                mxPt.FillVisible = avData(0)
                If avData(0) And avData(2) >= 0 Then mxPt.FillTransparency = avData(2)
                CarryDataLabelRow avData(4), _
                    mxDSrs.InstanceUID & "_" & Me.MapIDsHandler.GetSeriesPointSerialNumber(mxPt.BuiltInObject.Name), _
                    eOldDShpType, eNewDShpType
                '-- a pie's labels are its points' : one by one ; a bar or circle series has one, shown as the series'
                If eNewDShpType = peOBJ_MTYPES_DSHPTYP_PIECHART Then sTokenArg = mxPt.InstanceUID Else sTokenArg = vbNullString
                .DataChart.SetSeriesDataLabelsVisible True, mxDSrs.InstanceUID, False, sTokenArg
                If Not avData(3) Then .DataChart.SetSeriesDataLabelsVisible False, mxDSrs.InstanceUID, False, sTokenArg
            Next
        Next

    End With

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataShapes.ApplyCarriedChart", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Copies an old data label's row of the attributes table onto the new label's, keeping of the
'                   new row what the new family alone decides
'-- Prerequisites : both rows exist : the old one from the old chart, the new one from the default labels
'                   (mxDataSeriesLabel>DefaultLabelFormatting)
'-- Invoked       : Me>ApplyCarriedChart
'-- Args          : sOldLblUID - the old label's UID ; sNewLblUID - the new one's
'                   eOldDShpType - the old family ; eNewDShpType - the new one
'-- N.B           : the new row keeps its position, which differs from one family to the next. The value
'                   shows through ShowBubbleSize on a circle, ShowValue elsewhere
'                   (mxDataChart>SetSeriesDataLabelsValueVisible)
'-- N.B           : the SHOWPERCENTAGE column means "share of the pie" on a pie and "value in percent"
'                   elsewhere (mxDataSeriesLabel>NumberFormatInPercent) : from or to a pie, the value
'                   content keeps the new family's defaults and the number format loses its percent
'----------------------------------------------------------
Private Sub CarryDataLabelRow( _
    ByVal sOldLblUID As String, _
    ByVal sNewLblUID As String, _
    ByVal eOldDShpType As peOBJ_MTYPES_DSHPTYPS, _
    ByVal eNewDShpType As peOBJ_MTYPES_DSHPTYPS)

    On Error GoTo ErrH:

Dim gpcTbl          As gpcTable
Dim avOld           As Variant
Dim vAttribute      As Variant
Dim bValueShown     As Boolean

    Set gpcTbl = Me.ParentMap.MapShapes.MapShapesAttributesTable
    avOld = gpcTbl.GetRowValues(sOldLblUID)     'raises when absent : every label drawn has its row

'---- What every family shares
    For Each vAttribute In Array( _
        peTBL_MSHPATTS_FONTSIZE, peTBL_MSHPATTS_FONTCOLOR, _
        peTBL_MSHPATTS_FILLVISIBLE, peTBL_MSHPATTS_FILLCOLOR, peTBL_MSHPATTS_FILLTRANSPARENCY, _
        peTBL_MSHPATTS_LINEVISIBLE, peTBL_MSHPATTS_LINECOLOR, peTBL_MSHPATTS_LINETRANSPARENCY, _
        peTBL_MSHPATTS_WORDWRAP, peTBL_MSHPATTS_NUMBERFORMAT, peTBL_MSHPATTS_DIGITSCOUNT, _
        peTBL_MSHPATTS_SHOWSERIESNAME, peTBL_MSHPATTS_SHOWCATEGORYNAME, peTBL_MSHPATTS_SHOWLEGENDKEY)
        gpcTbl.Item(vAttribute, sNewLblUID) = avOld(vAttribute)
    Next

'---- The value content
    If eOldDShpType <> peOBJ_MTYPES_DSHPTYP_PIECHART And eNewDShpType <> peOBJ_MTYPES_DSHPTYP_PIECHART Then
        If eOldDShpType = peOBJ_MTYPES_DSHPTYP_CCLCHART Then
            bValueShown = avOld(peTBL_MSHPATTS_SHOWBUBBLESIZE)
        Else
            bValueShown = avOld(peTBL_MSHPATTS_SHOWVALUE)
        End If
        gpcTbl.Item(peTBL_MSHPATTS_SHOWVALUE, sNewLblUID) = bValueShown And (eNewDShpType <> peOBJ_MTYPES_DSHPTYP_CCLCHART)
        gpcTbl.Item(peTBL_MSHPATTS_SHOWBUBBLESIZE, sNewLblUID) = bValueShown And (eNewDShpType = peOBJ_MTYPES_DSHPTYP_CCLCHART)
        gpcTbl.Item(peTBL_MSHPATTS_SHOWPERCENTAGE, sNewLblUID) = avOld(peTBL_MSHPATTS_SHOWPERCENTAGE)
    ElseIf eOldDShpType <> peOBJ_MTYPES_DSHPTYP_PIECHART Then
        gpcTbl.Item(peTBL_MSHPATTS_NUMBERFORMAT, sNewLblUID) = _
            Me.ParentMap.Parent.MapsNumbersUtils.SetNumberFormatPercent(avOld(peTBL_MSHPATTS_NUMBERFORMAT), False)
    End If

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataShapes.CarryDataLabelRow", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : The ufFormatting2 controls whose saved state follows a chart type change across families :
'                   those of the attributes the new charts take over (Me>ApplyCarriedChart)
'-- Prerequisites : none
'-- Invoked       : Me>ModifyDataShapesChartType
'-- Args          : eOldDShpType - the old family ; eNewDShpType - the new one
'-- Returns       : the control functions, as lower-case keys (mxMapBackupSheet>RenameUfFrmtngControlsOfTokens)
'-- N.B           : lower case : the designer spells some read-out labels otherwise (CLabel_OffSetH, CSpBtn_OffsetH).
'                   Left out, back to the form's defaults as the model is : the outlines (LineVis), the label
'                   positions (LblPos1-4), the coefficient (SetCoef : bars' height, bubbles' scale), the bars'
'                   settings, the group calculation, the legends and the shapes' order. The value and percent
'                   controls follow between bars and circles only (Me>CarryDataLabelRow)
'----------------------------------------------------------
Private Function CarriedControlFunctions( _
    ByVal eOldDShpType As peOBJ_MTYPES_DSHPTYPS, _
    ByVal eNewDShpType As peOBJ_MTYPES_DSHPTYPS) As gpcDictionary

    On Error GoTo ErrH:

Dim dctFunctions    As gpcDictionary
Dim vFunction       As Variant

    Set dctFunctions = New gpcDictionary
    For Each vFunction In Array( _
        peShpVisb, peFillVis, _
        peTtlVisb, peTFilVis, peTLneVis, peTFntSiz, _
        peLblVisb, peLDtaNme, peLDtaLgd, peLFilVis, peLLneVis, peLFntSiz, peDgtsCnt, _
        pePositnP, pePositnV, pePositnH, peOffsetV, peOffsetH)
        dctFunctions(LCase$(Me.MapIDsHandler.SetControlFunction(vFunction))) = True
    Next
    If eOldDShpType <> peOBJ_MTYPES_DSHPTYP_PIECHART And eNewDShpType <> peOBJ_MTYPES_DSHPTYP_PIECHART Then
        dctFunctions(LCase$(Me.MapIDsHandler.SetControlFunction(peLblVlue))) = True
        dctFunctions(LCase$(Me.MapIDsHandler.SetControlFunction(peLblPcnt))) = True
    End If

    Set CarriedControlFunctions = dctFunctions

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataShapes.CarriedControlFunctions", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : draws DataShape objects
'-- Prerequisites : Me.Parent.SectorsGroups, Me.Parent.SectorShapes, Me.Parent.DataShapeTypes
'-- Invoked       : Me>CreateAllDataShapes, >CreateGroupsDataShapes, >ModifyDataShapes
'-- Args          : draw groups shapes only, as Boolean
'-- N.B           : each shape is centred on an anchor : the sector's anchor point, computed at the drawing
'                   on the very path drawn (mxSector>GetSvgAnchorPoint), a group's box's centre. A chart puts its own anchor
'                   point there (mxDataChart>GetAnchorOffset : the bubbles' centre, the bars' base, the
'                   plot's centre for a pie) - the same rule as mxDataShape>SetPosition. Done at the
'                   drawing, once the series and the common scale are set (SetChartDefaultFormatting)
'----------------------------------------------------------
Private Sub DrawDataShapes(Optional ByVal bGroupsOnly As Boolean)

   On Error GoTo ErrH:

Dim oShp                As Shape
Dim mxDShpType          As mxDataShapeType
Dim mxTkn               As mxDataShapeTypeToken
Dim mxDShp              As Variant 'mxDataShape. Defined as Variant for avoiding throwing error when creating objects implementing mxDataShape class
Dim mxDSrs              As mxDataSeries
Dim avMainSctShps()
Dim avIDsArrays()
Dim vIDsArray           As Variant
Dim vId                 As Variant
Dim sRefSectID          As String
Dim sShapeName          As String
Dim sglShapeTop         As Single, sglShapeLeft As Single
Dim oGeoTransform       As mxGeoSheetTransform
Dim dblAnchorX          As Double, dblAnchorY As Double
Dim dblCentreDX         As Double, dblCentreDY As Double
Dim dblSvgX             As Double, dblSvgY As Double
Dim sProgressText       As String
Dim lPercent            As Long
Dim lLastPercent        As Long
Dim i                   As Long
Dim sglStandardHeight   As Single
Dim sglStandardWidth    As Single

'---- ungroup map if grouped
    Dim bMpGrpd As Boolean
    bMpGrpd = Me.ParentMap.Grouped
    If bMpGrpd Then Me.Parent.MapFormatter.UnGroupShapes

'---- temp array of groups shapes IDs ; an empty group has no data shape
    If Me.Parent.AreGroupsDefined = True Then
        Dim mxSctGrp As mxSectorsGroup
        ReDim avGroupsIDs(1 To Me.Parent.SectorsGroups.Count)
        i = 0
        For Each mxSctGrp In Me.Parent.SectorsGroups
            If mxSctGrp.HasMembers Then
                i = i + 1
                avGroupsIDs(i) = mxSctGrp.PseudoDShpId
            End If
        Next
        If i = 0 Then _
            Err.Raise peERR_ERRHDL_CODENBR_UNEXPECTEDACTION, "mxDataShapes.DrawDataShapes", _
                      "No group of the map holds a sector"
        ReDim Preserve avGroupsIDs(1 To i)
    End If
    
'---- temp array of main SectorShapes IDs
    Dim mxSctShp As mxSectorShape
    i = 1
    For Each mxSctShp In Me.Parent.SectorShapes
        If mxSctShp.IsMain = True Then
            ReDim Preserve avMainSctShps(1 To i)
            avMainSctShps(i) = mxSctShp.ShapeUID
            i = i + 1
        End If
    Next

'---- Array of IDs arrays
    If bGroupsOnly Then
        avIDsArrays = Array(avGroupsIDs)
    Else
        avIDsArrays = Array(avMainSctShps, avGroupsIDs)
    End If
    
    
'---- Initializes Shapes count
    Dim lShpCount As Long, lShpIndex As Long
    For Each vIDsArray In avIDsArrays
        lShpCount = lShpCount + UBound(vIDsArray, 1)
    Next
        
'---- Loads ufProgressBar
    With ufProgressBar
        .SetUfAppearanceOnLoading
        .Show vbModeless
    End With
    ufProgressBar.UpdateProgressBar 0
    sProgressText = ThisWorkbook.Maps.MapsLocalizer.GetText("UFM_UFPRGSBR_MSG_TEXT_DRAWINGINPROGRESS")
    lLastPercent = -1
    ufProgressBar.AddMessage sProgressText


'---- The default frame of a data shape (a chart's height : its type's, below ; a circle chart then takes its own width, mxDataChart>LayoutBubbleChart)
    sglStandardHeight = Me.DataShapesFormatter.DEFAULTFRAMEHEIGHT
    sglStandardWidth = Me.DataShapesFormatter.DEFAULTFRAMEWIDTH

   
'---- One SVG -> sheet transform for the whole drawing : it measures the map at its first anchor point
    Set oGeoTransform = New mxGeoSheetTransform
    Set oGeoTransform.Parent = Me.ParentMap


'---- Adds DataShapes for each group or each sector (for each ID of each array)
         
    For Each vIDsArray In avIDsArrays
        
        If Not fmodArraysFunctions.IsArrayEmpty(vIDsArray) Then
        
        For Each vId In vIDsArray
           
         '-- ProgressBar
        lShpIndex = lShpIndex + 1
        lPercent = Int(100 * lShpIndex / lShpCount)
        If lPercent <> lLastPercent Then
            lLastPercent = lPercent
            Dim sProgressLabel As String
            sProgressLabel = vId
            On Error Resume Next
            sProgressLabel = Me.ParentMap.MapShapes(vId).GetLabelFromShapeID
            Err.Clear: On Error GoTo ErrH:
            ufProgressBar.UpdateLastMessage sProgressText & sProgressLabel & " (" & lShpIndex & " / " & lShpCount & ")"
            ufProgressBar.UpdateProgressBar lShpIndex / lShpCount
            'Cancellation checkpoint, inside the throttle : the flag can only change while UpdateProgressBar yields (its DoEvents)
            If ThisWorkbook.Maps.OperationCancelRequested Then _
                Err.Raise peERR_ERRHDL_CODENBR_USERCANCELLED, "mxDataShapes.DrawDataShapes", _
                          ThisWorkbook.Maps.MapsLocalizer.GetText("MBX_USRWARNG_MSG_TEXT_OPERATIONCANCELLED")
        End If
            
'---- Initializes position variables for DataShapes creation
    '-- Groups : the anchor is the group box's centre
            If Me.MapIDsHandler.HasIDAGroupIDSuffix(vId) Then
                ' Reference sector ID
                sRefSectID = Me.MapIDsHandler.GetIDWithoutSuffix(vId)
                With Me.Parent.SectorsGroups.Item(Me.MapIDsHandler.GetIDGroupID(vId))
                    dblAnchorX = .Left + .Width / 2
                    dblAnchorY = .top + .Height / 2
                End With
            Else
    '-- Sectors : the anchor is the sector's anchor point, computed at the drawing on the very path drawn.
    '   vId is the main sector shape's ShapeUID, i.e. its name : no Shapes(name) lookup to read it back
                ' Reference sector ID
                sRefSectID = Me.MapIDsHandler.GetIDWithoutSuffix(vId)
                Me.Parent.Sectors(Me.Parent.SectorShapes(vId).SectorParentedID).GetSvgAnchorPoint dblSvgX, dblSvgY
                oGeoTransform.SvgToSheet dblSvgX, dblSvgY, dblAnchorX, dblAnchorY
            End If
            'Top and left : the standard box centred on the anchor ; a chart then moves its plot area there (below)
            sglShapeTop = dblAnchorY - sglStandardHeight / 2
            sglShapeLeft = dblAnchorX - sglStandardWidth / 2


'---- Creates mxDataShape objects and underlying excel shapes according to type of shape
            For Each mxDShpType In Me.Parent.DataShapeTypes
                
                '-- groups' datashapes are drawn for every type and token, whatever the data-choice changes,
                '   each time the groups change : the groups modification has just deleted them all
                If mxDShpType.IsDrawable And (mxDShpType.IsNew Or bGroupsOnly) Then

                    For Each mxTkn In mxDShpType.Tokens

                        If (mxTkn.IsNew Or bGroupsOnly) _
                          And ( _
                          (mxTkn.MapObjectType = peContainerObjType) _
                          Or (Me.MapIDsHandler.IsType(mxTkn.TypeID, peSector, peLabel)) _
                          Or (Me.MapIDsHandler.IsType(mxTkn.TypeID, peLabelShape, peLabel))) Then 'N.B: draws only containers and labels
                        
                            '-- Creates new DataShape according to type
                            sShapeName = sRefSectID & mxTkn.TokenID
                            Set mxDShp = CreateNewDataShape(mxDShpType.BuiltInShapeType)
                            Select Case mxDShpType.BuiltInShapeType
                                '- Built-in shape for DataShapeLabels
                                Case Me.ParentMap.Parent.MapsChartTypes.DefaultBuiltinTypeForDShapeLabel
                                    Set oShp = Me.ParentMap.MapShapesDrawer.DrawMapShape( _
                                        peOBJ_DRAWER_SHPTYPE_AUTOSHAPE, _
                                        Me.ParentMap.Parent.MapsChartTypes.DefaultBuiltinTypeForDShapeLabel, _
                                        sglShapeLeft, sglShapeTop, sglStandardWidth, sglStandardHeight)                                '- Built-in shape for DataShapeXCharts
                                Case Else
                                    Set oShp = _
                                        mxDShp.DataChart.AddChartShape( _
                                        Me.ParentMap.MapShapesDrawer, mxDShpType.BuiltInShapeType, sShapeName, _
                                        sglShapeLeft, sglShapeTop, sglStandardWidth, _
                                        Me.DataShapesFormatter.GetDefaultFrameHeight(mxDShpType.BuiltInShapeType))
                            End Select
                            oShp.Name = sShapeName
                            
                            '-- Adds DataShape to collection
                            AddDataShape oShp, mxDShp  'Must be placed here before adding series to chart
                                                            
                            '-- Manages chart if DataShape has one
                            If oShp.HasChart Then
                                With mxDShp.DataChart
                                    'N.B. : .DataSeriesCollection.Parent and .DataSeriesLabels.Parent are instantiated at .DataChart initialization
                                '- Adds series
                                    .AddSeriesToNewChart mxDShpType 'Throws error if mxDShp.parent is not defined
                                '- Adds DataLabels with default formatting
                                    For i = 1 To .Chart.FullSeriesCollection.Count
                                        .SetSeriesDataLabelsVisible True, .Chart.FullSeriesCollection(i).Name, True
                                    Next
                                '- Sets default chart format
                                    .SetChartDefaultFormatting
                                    'Gets around a bug : when drawing 3D bubbles, procedure only draws normal bubbles
                                    If mxDShpType.BuiltInShapeType = xlBubble3DEffect Then
                                        .ModifyChartType xlBubble3DEffect
                                        For Each mxDSrs In .DataSeriesCollection
                                        .ModifySeriesFormula mxDSrs.InstanceUID
                                        Next
                                        .ApplyCommonScale       'the layout again : the type switch may reset it
                                    End If
                                '- Puts the chart's anchor point on the anchor, not the chart's centre (mxDataChart>GetAnchorOffset)
                                    .GetAnchorOffset dblCentreDX, dblCentreDY
                                    mxDShp.Left = dblAnchorX - dblCentreDX
                                    mxDShp.top = dblAnchorY - dblCentreDY
                                End With
                            Else
                                '- A label : a thin outline and a half-transparent fill, not the theme's style
                                mxDShp.SetLabelDefaultFormatting
'- ...centred on the anchor : its text autosize shrinks the standard box and keeps its
'  left edge, which would leave the label off to the left
                                mxDShp.Left = dblAnchorX - mxDShp.Width / 2
                                mxDShp.top = dblAnchorY - mxDShp.Height / 2
                            End If
                        
                        End If
                    
                    Next
                    
                End If

            Next
                
        Next vId
        
        End If
    
    Next vIDsArray
    
'---- Groups map if it was grouped at the beginning fo procedure
    If bMpGrpd Then Me.ParentMap.MapFormatter.GroupShapes


'---- Closes progress bar
    Unload ufProgressBar

    Exit Sub

ErrH:
    Dim lErrN As Long, sErrSrc As String, sErrDesc As String, lErrLine As Long
    lErrN = Err.Number: sErrSrc = Err.Source: sErrDesc = Err.Description: lErrLine = Erl
    On Error Resume Next
    Unload ufProgressBar
    On Error GoTo 0
    fmodErrors_RaiseError lErrN, sErrSrc, "mxDataShapes.DrawDataShapes", sErrDesc, lErrLine
    
End Sub


'----------------------------------------------------------
' Events (Class)
'----------------------------------------------------------

Private Sub Class_Initialize()
    #If mxDEBUG Then
    plDataShapesInstances = plDataShapesInstances + 1
    #End If
   Set ciDataShapes = New Collection
   Set cpDataShapesFormatter = New mxDataShapesFormatter
   Set cpDataShapesFormatter.Parent = Me
End Sub

Private Sub Class_Terminate()
    #If mxDEBUG Then
    plDataShapesInstances = plDataShapesInstances - 1
    #End If
End Sub
