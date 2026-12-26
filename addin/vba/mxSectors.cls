VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "mxSectors"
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
' Class name    : mxSectors
' Hierarchy     : ThisWorkbook > mxMaps > mxMap > mxSectors
' Purpose       : Collection of mxSector objects. Instantiated three times per map :
'                 Sectors (drawn selection), SourceSectors (whole source) and
'                 SourceBackgroundShapes (background rows of the source)
' Depends on    : mxSector, mxMap, mxMapIDsHandler, mxMapBackupSheet, mxMapSourceSheet,
'                 gpcTable, gpcDictionary
'
'------------------------------------------------------------------------------


'--------------------------------------
' Enumerations
'--------------------------------------
' Private Enum ceTBL_LSKEYS_SCTSONMP_BACKUP                                             : 1-based lists keys of the backup gpcTable
'--------------------------------------

'--------------------------------------
' Properties
'--------------------------------------
' Count                                 Long                                Read-Only   : sectors count
' NewEnum                               IUnknown                            Read-Only   : enumerator for For Each (hidden member)
' Item                                  mxSector                            Read-Only   : by index or InstanceUID (default member)
' Parent                                mxMap                               Read-Write  : write-once
' ParentMap                             mxMap                               Read-Write  : also wires MapIDsHandler
' MapIDsHandler                         mxMapIDsHandler                     Read-Only   : set through ParentMap
'--------------------------------------

'--------------------------------------
' Methods
'--------------------------------------
' Public  Add                           (ByVal sParentedID As String) As mxSector       : creates and registers one sector
' Public  Remove                        (ByVal vIndexOrInstanceUID As Variant)          : unparents and removes one sector
' Public  Clear                         ()                                              : unparents all and resets the collection
' Public  Exists                        (ByVal sKey As String) As Boolean               : True when the key is registered
' Public  Init                          (ByRef avGroupedIDs As Variant)                 : builds the drawn selection from the tree
' Public  SaveToSheet                   ()                                              : persists the collection to the backup
' Public  Load                          ()                                              : rebuilds the collection from the backup
'--------------------------------------

Option Explicit

'----- Class instance variable
Private ciSectors                       As Collection
Private cdctKeys                        As gpcDictionary

'----- Class properties variables
Private cpParent                        As mxMap
Private cpParentMap                     As mxMap
Private cpMapIDsHandler                 As mxMapIDsHandler

'----- Class variables
Private coBackupTable                   As gpcTable    'the backup table read at load, rewritten at every save (gpcTable>ToSheet clears its previous block)

'----- Class enums
Private Enum ceTBL_LSKEYS_SCTSONMP_BACKUP 'N.B: enum is 1-based as lists keys indexes in a gpcTable are 1-based
    ceLONGLABEL = 1
    ceSHORTLABEL
    ceLEVEL
    ceLEVELLABEL
    ceLONLATREFPOINT
    ceSVGANCHORPOINT
    ceBBOX
End Enum


'----------------------------------------------------------
' Properties
'----------------------------------------------------------

Public Property Get Count() As Long
    Count = ciSectors.Count
End Property

Public Property Get NewEnum() As IUnknown
Attribute NewEnum.VB_UserMemId = -4
   Set NewEnum = ciSectors.[_NewEnum]
End Property

Public Property Get Item(ByVal vIndexOrInstanceUID As Variant) As mxSector
Attribute Item.VB_UserMemId = 0
    
    On Error GoTo ErrH:
    
    Set Item = ciSectors.Item(vIndexOrInstanceUID)

    Exit Property
    
ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxSectors.Item(Get)", Err.Description, Erl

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


'----------------------------------------------------------
' Methods
'----------------------------------------------------------

'----------------------------------------------------------
'-- Purpose       : Creates one sector, wires it and registers it under its ParentedID
'-- Prerequisites : Me>ParentMap is bound
'-- Invoked       : Me>Init, >Load ; mxMapSourceSheet>InitSourceBackgroundShapes, >InitSourceSectors
'-- Args          : sParentedID = the sector ParentedID (= its InstanceUID)
'-- Returns       : the new mxSector
'----------------------------------------------------------
Public Function Add(ByVal sParentedID As String) As mxSector
   
    On Error GoTo ErrH:
   
Dim mxSector As mxSector

    Set mxSector = New mxSector
    With mxSector
        Set .Parent = Me
        Set .ParentMap = Me.ParentMap
        .InstanceUID = sParentedID
    End With
    ciSectors.Add mxSector, mxSector.InstanceUID
    If Not cdctKeys.Exists(mxSector.InstanceUID) Then cdctKeys.Add mxSector.InstanceUID, True
    
    Set Add = mxSector

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxSectors.Add", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Unparents and removes one sector from the collection
'-- Prerequisites : the sector exists (fail-loud otherwise)
'-- Invoked       : none (collection protocol, no live caller)
'-- Args          : vIndexOrInstanceUID = index or key of the sector
'----------------------------------------------------------
Public Sub Remove(ByVal vIndexOrInstanceUID As Variant)
    
    On Error GoTo ErrH:
    
    cdctKeys.Remove Item(vIndexOrInstanceUID).InstanceUID
    Set Item(vIndexOrInstanceUID).Parent = Nothing
    Set Item(vIndexOrInstanceUID).ParentMap = Nothing
    ciSectors.Remove vIndexOrInstanceUID
    
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxSectors.Remove", Err.Description, Erl
    
End Sub

'----------------------------------------------------------
'-- Purpose       : Unparents every sector and resets the collection
'-- Prerequisites : none
'-- Invoked       : mxMap>ReleaseMap
'-- Args          : none
'----------------------------------------------------------
Public Sub Clear()
   
    On Error GoTo ErrH:
   
Dim mxSector As mxSector
    
    For Each mxSector In ciSectors
        Set mxSector.Parent = Nothing
        Set mxSector.ParentMap = Nothing
    Next
    Set ciSectors = New Collection
    Set cdctKeys = New gpcDictionary
    
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxSectors.Clear", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : True when a sector with that key is registered (tolerant lookup)
'-- Prerequisites : none
'-- Invoked       : mxBackgroundShape>GetLabelFromShapeID ; mxGeoCodedShapes>DrawGCShape ;
'                   mxMap>DrawMap ; mxMapShapeText>InitText ;
'                   mxMapSourceSheet>InitSourceBackgroundShapes, >InitSourceSectors
'-- Args          : sKey = the sector key (ParentedID)
'-- Returns       : Boolean
'----------------------------------------------------------
Public Function Exists(ByVal sKey As String) As Boolean

    On Error GoTo ErrH:

    Exists = cdctKeys.Exists(sKey)

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxSectors.Exists", Err.Description, Erl
    
End Function

'----------------------------------------------------------
'-- Purpose       : Builds the drawn-sectors collection from the user's tree selection : filters the
'                   background shapes out, then copies the matching source sectors
'-- N.B           : writes through Me>Parent>Sectors : Me must be that very instance, not one of the two
'                   other roles
'-- Prerequisites : Me>Parent>SourceSectors is loaded
'-- Invoked       : mxMap>DrawMap
'-- Args          : avGroupedIDs = 2D array of the selected sectors GroupedIDs
'----------------------------------------------------------
Public Sub Init(ByRef avGroupedIDs As Variant)

    On Error GoTo ErrH:

Dim oDct    As Object, oDct2 As Object
Dim mxSct   As mxSector
Dim avTmp()
Dim sParentedID As String
Dim i       As Long
Const iGROUPEDID As Integer = 1

'---- Dictionary of background shapes
    Set oDct = New gpcDictionary
    Dim vBgdType As Variant
    avTmp = Me.Parent.MapSourceSheet.GetMapDataParentedIDToBgdTypeArray
    For i = LBound(avTmp, 1) To UBound(avTmp, 1)
        sParentedID = avTmp(i, LBound(avTmp, 2))
        If Not oDct.Exists(sParentedID) Then
            vBgdType = avTmp(i, UBound(avTmp, 2))
            If vBgdType <> vbNullString Then oDct(sParentedID) = vbNullString
        End If
    Next i

'---- Dictionary of selected sectors
    Set oDct2 = New gpcDictionary
    For i = LBound(avGroupedIDs) To UBound(avGroupedIDs)
        sParentedID = Me.MapIDsHandler.GetIDWithoutGroupPrefix(avGroupedIDs(i, iGROUPEDID))
        If Not oDct.Exists(sParentedID) And Not oDct2.Exists(sParentedID) Then oDct2(sParentedID) = vbNullString
    Next i

'---- Implementation of ParentMap>Sectors
    For Each mxSct In Me.Parent.SourceSectors
        If oDct2.Exists(mxSct.ParentedID) Then
            Me.Add mxSct.ParentedID
            With Me.Item(mxSct.ParentedID)
                .GroupedID = mxSct.GroupedID
                .GroupID = mxSct.GroupID
                .ParentedID = mxSct.ParentedID
                .ParentSectorParentedID = mxSct.ParentSectorParentedID
                .SourceID = mxSct.SourceID
                .Level = mxSct.Level
                .LevelLabel = mxSct.LevelLabel
                .LongLabel = mxSct.LongLabel
                .ShortLabel = mxSct.ShortLabel
                .LonLatRefPoint = mxSct.LonLatRefPoint
                .Bbox = mxSct.Bbox
            End With
        End If
    Next
    
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxSectors.Init", Err.Description, Erl
    
End Sub

'----------------------------------------------------------
'-- Purpose       : Persists the sectors collection (labels, level, reference and anchor points, bbox) to the backup sheet
'-- Prerequisites : Me is populated ; Me>Parent>MapBackupSheet resolves. At the drawing : after the sector
'                   shapes, which compute each sector's anchor point (mxSectorShapes>CreateAllSectorShapes)
'-- Invoked       : mxMap>DrawMap ; mxSectorsGroups>FinishGroupsModification
'-- Args          : none
'----------------------------------------------------------
Public Sub SaveToSheet()

    On Error GoTo ErrH:

Dim mxSct   As mxSector
Dim gpcTbl  As gpcTable
Dim avTmp()
Dim i       As Long
    
    avTmp = Array("LongLabel", "ShortLabel", "Level", "LevelLabel", "LonLatRefPoint", "SvgAnchorPoint", "Bbox")  'N.B:table constants

    '-- The table read at load is the one rewritten : it knows the block it read, which gpcTable>ToSheet
    '   clears before writing. A new table would leave the last rows of a longer block on the sheet
    If coBackupTable Is Nothing Then Set coBackupTable = New gpcTable Else coBackupTable.Clear
    Set gpcTbl = coBackupTable
    
    With gpcTbl
        
        For i = LBound(avTmp) To UBound(avTmp): .AddNewList avTmp(i): Next
        
        For Each mxSct In Me
            .AddToList ceLONGLABEL, mxSct.GroupedID, mxSct.LongLabel
            .AddToList ceSHORTLABEL, mxSct.GroupedID, mxSct.ShortLabel
            .AddToList ceLEVEL, mxSct.GroupedID, mxSct.Level
            .AddToList ceLEVELLABEL, mxSct.GroupedID, mxSct.LevelLabel
            .AddToList ceLONLATREFPOINT, mxSct.GroupedID, mxSct.LonLatRefPoint
            .AddToList ceSVGANCHORPOINT, mxSct.GroupedID, mxSct.SvgAnchorPoint
            .AddToList ceBBOX, mxSct.GroupedID, mxSct.Bbox
        Next
                        
        Me.Parent.MapBackupSheet.SaveTableSectors gpcTbl
  
    End With

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxSectors.SaveToSheet", Err.Description, Erl
End Sub

'----------------------------------------------------------
'-- Purpose       : Rebuilds the sectors collection from the backup block, re-deriving the
'                   whole IDs family from each GroupedID
'-- Prerequisites : a backup exists ; Me>Parent>MapBackupSheet resolves
'-- Invoked       : mxMaps>LoadMap
'-- Args          : none
'----------------------------------------------------------
Public Sub Load()

    On Error GoTo ErrH:

Dim gpcTbl      As gpcTable
Dim mxMpIDsHdlr As mxMapIDsHandler
Dim vGroupedID  As Variant
Dim sParentedID     As String
Dim iLvl        As Integer
    
    With Me.Parent
        Set gpcTbl = .MapBackupSheet.LoadTableSectors
        Set coBackupTable = gpcTbl          'kept : the next save rewrites this very table, and so clears its block
        Set mxMpIDsHdlr = .MapIDsHandler
    End With
    
'---- Loads Sectors
    For Each vGroupedID In gpcTbl.RowsHeaders
        iLvl = Val(gpcTbl(ceLEVEL, vGroupedID))
        sParentedID = mxMpIDsHdlr.GetIDParentedIDFromGroupedID(vGroupedID, iLvl)
        Me.Add sParentedID
        With Me.Item(sParentedID)
            .GroupedID = vGroupedID
            .GroupID = mxMpIDsHdlr.GetIDGroupID(.GroupedID)
            .ParentedID = .InstanceUID
            .SourceID = mxMpIDsHdlr.GetIDSourceIDFromGroupedID(.GroupedID)
            .Level = iLvl
            .ParentSectorParentedID = mxMpIDsHdlr.GetIDParentSectorParentedIDFromParentedID(.ParentedID, iLvl)
            .LongLabel = gpcTbl(ceLONGLABEL, vGroupedID)
            .ShortLabel = gpcTbl(ceSHORTLABEL, vGroupedID)
            .LevelLabel = gpcTbl(ceLEVELLABEL, vGroupedID)
            .LonLatRefPoint = gpcTbl(ceLONLATREFPOINT, vGroupedID)
            .SvgAnchorPoint = gpcTbl(ceSVGANCHORPOINT, vGroupedID)
            .Bbox = gpcTbl(ceBBOX, vGroupedID)
        End With
    Next
    
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxSectors.Load", Err.Description, Erl

End Sub


'----------------------------------------------------------
' Events (Class)
'----------------------------------------------------------

Private Sub Class_Initialize()
   Set ciSectors = New Collection
   Set cdctKeys = New gpcDictionary
End Sub
