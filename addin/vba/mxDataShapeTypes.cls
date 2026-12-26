VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "mxDataShapeTypes"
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
' Class name    : mxDataShapeTypes
' Hierarchy     : ThisWorkbook > mxMaps > mxMap > mxDataShapeTypes
' Purpose       : Collection of mxDataShapeType objects (the data types drawn on a map)
' Depends on    : mxDataShapeType, mxMap, mxMapIDsHandler, mxUForm, gpcTable, gpcDictionary
'
'------------------------------------------------------------------------------


'--------------------------------------
' Enumerations
'--------------------------------------
' Private Enum ceTBL_LSKEYS_DSHPTYPS_BACKUP                                             : 1-based lists keys of the backup gpcTable
'--------------------------------------

'--------------------------------------
' Properties
'--------------------------------------
' Count                                 Long                                Read-Only   : types count
' NewEnum                               IUnknown                            Read-Only   : enumerator for For Each (hidden member)
' Item                                  mxDataShapeType                     Read-Only   : by index or InstanceUID (default member)
' Parent                                mxMap                               Read-Write  : write-once ; parent map
' ParentMap                             mxMap                               Read-Write  : also wires MapIDsHandler
' MapIDsHandler                         mxMapIDsHandler                     Read-Only   : set through ParentMap
' DataShapeTypeTokenTypeIDs             gpcDictionary                       Read-Only   : dictionary token-ID -> type-ID
'--------------------------------------

'--------------------------------------
' Methods
'--------------------------------------
' Public  AddDataShapeType              (ByVal sDShpTypeID As String, _
'                                       ByVal vBuiltInShapeType As Variant) _
'                                                                    As mxDataShapeType : creates and registers one type
' Public  Remove                        (ByVal vIndexOrInstanceUID As Variant)          : removes one type from the collection
' Public  Clear                         ()                                              : empties the collection
' Public  Exists                        (ByVal sKey As String) As Boolean               : True when the key is registered
' Public  InitDTypesAndDTypeTokens      (ByRef mxUFrm As mxUForm)                       : builds the types and their tokens from the form
' Public  Load                          ()                                              : rebuilds the types from the backup sheet
' Public  SaveToSheet                   ()                                              : persists the types to the backup sheet
' Public  ClearOnSheet                  ()                                              : clears the types backup on the sheet
' Public  GetDShapeTypeFromXlChartType  (ByVal exlChtType As XlChartType) _
'                                         As peOBJ_MTYPES_DSHPTYPS                      : maps an Excel chart type to a data-shape type
' Public  GetMapShapeTypeFromXlShapeType(ByVal iBuiltInShapeType As Integer) As String  : maps an Excel shape type to a map-shape type
' Public  GetSectorColorDShapeType      (ByVal iSctrsLayerNbr As Integer) _
'                                                                    As mxDataShapeType : the sector-color type of a layer
' Public  GetTokenFromTokenID           (ByVal sTokenID As String) _
'                                                              As mxDataShapeTypeToken : returns a token from its ID ; Nothing when absent
' Public  GetTokenIDFromDataColumn      (ByVal lDataColumn As Long) As String           : returns the first calc token that reads a data column ; "" when none
'--------------------------------------

Option Explicit

'----- Class instance variable
Private ciDataShapeTypes                As Collection

'----- Class properties variables
Private cpParent                        As mxMap
Private cpParentMap                     As mxMap
Private cpMapIDsHandler                 As mxMapIDsHandler
Private cpDataShapeTypeTokenTypeIDs     As Object

'----- Class variables
Private coBackupTable                   As gpcTable    'the backup table read at load, rewritten at every save (gpcTable>ToSheet clears its previous block)

'----- Class constants
Private Const ciNONNUMVALDATACOLINDEX   As Integer = 0

'----- Class enums
'N.B: enum is 1-based as lists keys indexes in a gpcTable are 1-based
Private Enum ceTBL_LSKEYS_DSHPTYPS_BACKUP
    ceDATASHAPETYPEID = 1
    ceSHAPETYPE
    ceDATALABEL
    ceDATACOLUMNINDEXINSOURCE
End Enum


'----------------------------------------------------------
' Properties
'----------------------------------------------------------

Public Property Get Count() As Long
    Count = ciDataShapeTypes.Count
End Property

Public Property Get NewEnum() As IUnknown
Attribute NewEnum.VB_UserMemId = -4
   Set NewEnum = ciDataShapeTypes.[_NewEnum]
End Property

Public Property Get Item(ByVal vIndexOrInstanceUID As Variant) As mxDataShapeType
Attribute Item.VB_UserMemId = 0
   Set Item = ciDataShapeTypes.Item(vIndexOrInstanceUID)
End Property

''''''''''''''
' Parent
''''''''''''''
Public Property Set Parent(mxParent As mxMap)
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
' DataShapeTypeTokenTypeIDs
''''''''''''''
Public Property Get DataShapeTypeTokenTypeIDs() As gpcDictionary
    Set DataShapeTypeTokenTypeIDs = cpDataShapeTypeTokenTypeIDs
End Property


'----------------------------------------------------------
' Methods
'----------------------------------------------------------

'----------------------------------------------------------
'-- Purpose       : adds a new item to collection
'-- Prerequisites : none
'-- Invoked       : Me>InitDTypesAndDTypeTokens, >Load ; mxDataShapes>ModifyDataShapesChartType
'-- Args          : DatShapeTypeID as string, BuiltInShapeType as variant
'-- Returns       : new item as mxDataShapeType
'----------------------------------------------------------
Public Function AddDataShapeType( _
    ByVal sDShpTypeID As String, _
    ByVal vBuiltInShapeType As Variant) As mxDataShapeType
   
    On Error GoTo ErrH:
   
Dim mxDShpType As mxDataShapeType
    
    Set mxDShpType = New mxDataShapeType
    With mxDShpType
        Set .Parent = Me
        Set .ParentMap = Me.ParentMap
        .InstanceUID = sDShpTypeID
        .DType = Me.MapIDsHandler.GetDataShapeTypeFromID(.InstanceUID)
        .BuiltInShapeType = vBuiltInShapeType
        
        '-- two undrawn kinds of datatypes :
        '   > sector colors : paint the existing sector shapes instead of adding any
        '   > sector labels obey the map-level opt-out - the type stays (the D00
        '   slot is reserved and every metamodel consumer keeps resolving), only its shapes
        '   are never created.
        Select Case True
            Case vBuiltInShapeType = Me.ParentMap.Parent.MapsChartTypes.BuiltInShapeTypeForSectorsColor
                .IsDrawable = False
            Case Me.MapIDsHandler.IsType(sDShpTypeID, peSector, peLabel)
                .IsDrawable = Me.ParentMap.AreSectorLabelsDrawn
            Case Else
                .IsDrawable = True
        End Select
        
        .IsNew = True
    End With
    
    ciDataShapeTypes.Add mxDShpType, mxDShpType.InstanceUID
    Set AddDataShapeType = mxDShpType

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataShapeTypes.AddDataShapeType", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : removes item from collection
'-- Prerequisites : existing item
'-- Invoked       : mxDataShapes>ModifyDataShapesChartType
'-- Args          : item index or instenceUID
'----------------------------------------------------------
Public Sub Remove(ByVal vIndexOrInstanceUID As Variant)
    
    On Error GoTo ErrH:
    
    Item(vIndexOrInstanceUID).ReleaseType
    ciDataShapeTypes.Remove vIndexOrInstanceUID
    
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataShapeTypes.Remove", Err.Description, Erl
    
End Sub

'----------------------------------------------------------
'-- Purpose       : clears collection
'-- Prerequisites : none
'-- Invoked       : Me>ClearOnSheet ; mxMap>BackupDTypes, >ReleaseMap, >RollbackDShpTypesDataDShapes
'-- Args          : none
'----------------------------------------------------------
Public Sub Clear()
   
    On Error GoTo ErrH:
   
Dim mxDShpType As mxDataShapeType
    
    For Each mxDShpType In ciDataShapeTypes
        mxDShpType.ReleaseType
    Next
    Set ciDataShapeTypes = New Collection
    Set cpDataShapeTypeTokenTypeIDs = New gpcDictionary
    
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataShapeTypes.Clear", Err.Description, Erl
    
End Sub

'----------------------------------------------------------
'-- Purpose       : checks if item exists in collection
'-- Prerequisites : none
'-- Invoked       : Me>InitDTypesAndDTypeTokens, >Load ; mxDataShapes>ModifyDataShapes ;
'                   mxUfCtrlEventsHFormatting2>ResolveLegendSource
'-- Args          : key of the item looked for in the collection
'-- Returns       : true/false
'----------------------------------------------------------
Public Function Exists(ByVal sKey As String) As Boolean

    On Error GoTo ErrH:

Dim mxDShpType As mxDataShapeType

    On Error GoTo ErrH:

    On Error Resume Next
    Set mxDShpType = Me.Item(sKey)
    On Error GoTo ErrH:
    
    If Not mxDShpType Is Nothing Then Exists = True

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataShapeTypes.Exists", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : initiates Map > DataShapeTypes
'-- Prerequisites : ThisWorkBook.Maps.ActiveMap and user's DataShapeTypes choice in ufDataChoice
'-- Invoked       : mxMap>BackupDTypes, >InitDShpTypesDataDShapes, >UpdateDTypesAndDShapes
'-- Args          : user form (ufDataChoice) as mxUForm
'----------------------------------------------------------
Public Sub InitDTypesAndDTypeTokens(ByRef mxUFrm As mxUForm)
    
    On Error GoTo ErrH:

Dim oCtrls              As Controls
Dim oCtrl               As MSForms.control
Dim cDShapeTypesPpties  As New Collection
Dim gpcTbl              As gpcTable
Dim vKey                As Variant
Dim iBuiltInShapeType   As Variant
Dim vDShpTypeItem
Dim sDShpTypeType       As String, sDShpTypeID As String
Dim sDToken             As String
Dim sSerialID           As String, sSerialNumber As String
Dim sFrameName          As String
Dim iDCount             As Long
Dim i                   As Long, n As Long, k As Long
Const iSHAPETYPE        As Integer = 0
Const iDATACOUNT        As Integer = 1
Const iDSHAPETYPETYPE   As Integer = 2
Const iFRAMENAME        As Integer = 3

    With Me.MapIDsHandler

    Set gpcTbl = New gpcTable
    Set oCtrls = mxUFrm.UserForm.Controls


'---- Adds DataShapeType for sectors Labels, by default and whatever user's choice may be for other data
    
    '-- Adds SectorsLabels type to DataShapeTypes collection
    iBuiltInShapeType = _
        Me.ParentMap.Parent.MapsChartTypes.DefaultBuiltinTypeForDShapeLabel 'sets SectorsLabels builtin shapetype
    sSerialNumber = .SetSectorLabelTypeSerialNumber         'sets SectorsLabels type token serial number = 00
    sDShpTypeType = .SetMapShapeType(peSector, peLabel)     'sets SectorsLabels type = _sctLbl
    sDShpTypeID = .SetSectorLabelTypeID                     'sets SectorsLabels type ID = _sctLbl_T00
    Me.AddDataShapeType sDShpTypeID, iBuiltInShapeType

    '-- Stores DataShapeTypeToken properties in a temporary table
    ' N.B. : SectorsLabels type has only one token, even if multiple sets of sectors could be drawn
    sSerialID = .SetSectorLabelTypeSerialID '= D00
    sDToken = sDShpTypeType & sSerialID
    gpcTbl.AddNewList sDToken
    gpcTbl.AddToList sDToken, "DataShapeTypeID", sDShpTypeID
    gpcTbl.AddToList sDToken, "DataShapeTypeType", sDShpTypeType
    gpcTbl.AddToList sDToken, "SerialID", sSerialID
    gpcTbl.AddToList sDToken, "SerialNumber", sSerialNumber
    gpcTbl.AddToList sDToken, "DataLabel", "mxSectorLabels" 'N.B:constant
    gpcTbl.AddToList sDToken, "SrcColumnIndex", ciNONNUMVALDATACOLINDEX
    gpcTbl.AddToList sDToken, "BuiltInShapeType", iBuiltInShapeType
    gpcTbl.AddToList sDToken, "MapObjectType", peDataObjType


'---- Sets variables for adding other DataShapeTypes according to user's choices and stores them in cDShapeTypesPpties
'     Iterates over the series frames : an unticked frame keeps its place in the serial numbering
    i = 0
    Do
        On Error Resume Next
        Set oCtrl = Nothing
        Set oCtrl = oCtrls(.SetControlName(peCSpBtn, peObjtCnt, peAllLevels, peSeries, peNone, peContainerObjType, .MakeTwoDigitsSerial(i)))
        On Error GoTo ErrH:
        If oCtrl Is Nothing Then Exit Do ' no more frames, exit loop
        iDCount = oCtrl.Value

    '-- An unticked frame yields no type, only a placeholder that keeps the serials of the next frames,
    '   the sectors colours frame included : colours are optional.
        If Not oCtrls(.SetControlName(peChkBox, peDatActv, peAllLevels, peSeries, peNone, peContainerObjType, .MakeTwoDigitsSerial(i))).Value Then
            cDShapeTypesPpties.Add Array(0, iDCount, "", "")
            GoTo continueFrameLoop
        End If

    '-- i = 0 : sectors colors ; TOIMPROVE(feat.): sectors layers
    '   i >= 1 : a user series
        If i = 0 Then
            iBuiltInShapeType = Me.ParentMap.Parent.MapsChartTypes.BuiltInShapeTypeForSectorsColor
        Else
            Set oCtrl = oCtrls(.SetControlName(peCmbBox, peChrtTyp, peAllLevels, peSeries, peNone, peContainerObjType, .MakeTwoDigitsSerial(i)))
            iBuiltInShapeType = oCtrl.List(oCtrl.ListIndex, peCTL_CLSTBX_COLINDX_UFDCHC_CHARTTYPE)
        End If
        sDShpTypeType = Me.GetMapShapeTypeFromXlShapeType(iBuiltInShapeType)
        sFrameName = .SetControlName(peFrameC, peDChoice, peAllLevels, peSeries, peNone, peContainerObjType, .MakeTwoDigitsSerial(i))
        sDShpTypeID = sDShpTypeType & .SetMapObjectType(peTypeObjType) & .MakeTwoDigitsSerial(i + 1) '= xxxXxx_Tnn ; N.B: +1 because T00 is sctLbl, others DataTypes serials begin at T01

        cDShapeTypesPpties.Add Array(iBuiltInShapeType, iDCount, sDShpTypeType, sFrameName), sDShpTypeID

continueFrameLoop:
        i = i + 1
    Loop
    

'---- Adds user choosed DataShape types to DataShapeTypes collection
    Dim cComboBoxes As Collection
    n = 0 'Must be initialized to 0 in order to match previous i loop
    
    For Each vDShpTypeItem In cDShapeTypesPpties
        
        
        '-- Disabled-type placeholder (see first loop) : yields no token, but still
        '   advances n so the active types keep their original serial.
        '   N.B: every branch of this loop increments n exactly once (here or at the end)
        '        This is what keeps n aligned on the first loop's frame index.
        If vDShpTypeItem(iDSHAPETYPETYPE) = "" Then n = n + 1: GoTo continueBuildLoop
        
        Set cComboBoxes = New Collection
        For Each oCtrl In oCtrls(vDShpTypeItem(iFRAMENAME)).Controls
            If TypeName(oCtrl) = "ComboBox" Then cComboBoxes.Add oCtrl, oCtrl.Name
        Next
        
        For Each oCtrl In cComboBoxes
            
    '-- Sets choosen type builtin shapetype
            iBuiltInShapeType = vDShpTypeItem(iSHAPETYPE)
               
    '-- Adds choosen DataShapeType to DataShapeTypes collection
            sDShpTypeType = vDShpTypeItem(iDSHAPETYPETYPE)
            sDShpTypeID = sDShpTypeType & .SetMapObjectType(peTypeObjType) & .MakeTwoDigitsSerial(n + 1) '= xxxXxx_Tnn ; N.B: +1 because T00 is sctLbl, others DataTypes serials begin at T01
            If Not Me.Exists(sDShpTypeID) Then Me.AddDataShapeType sDShpTypeID, iBuiltInShapeType
            
    '-- Stores DataShapeTypeToken properties in a temporary table
            'Container token
            If .GetMapObjectType(oCtrl.Name) = peContainerObjType Then
              If (Not Val(iBuiltInShapeType) = Val(Me.ParentMap.Parent.MapsChartTypes.BuiltInShapeTypeForSectorsColor)) _
                And (Not Val(iBuiltInShapeType) = Val(Me.ParentMap.Parent.MapsChartTypes.DefaultBuiltinTypeForDShapeLabel)) Then 'skips procedure for sctClr and autLbl because they do not have any container
                sSerialNumber = .MakeTwoDigitsSerial(n)
                sSerialID = .SetMapObjectType(peContainerObjType) & sSerialNumber
                sDToken = sDShpTypeType & sSerialID
                If Not gpcTbl.ContainsList(sDToken) Then
                    gpcTbl.AddNewList sDToken
                    gpcTbl.AddToList sDToken, "DataShapeTypeID", sDShpTypeID
                    gpcTbl.AddToList sDToken, "DataShapeTypeType", sDShpTypeType
                    gpcTbl.AddToList sDToken, "SerialID", sSerialID
                    gpcTbl.AddToList sDToken, "SerialNumber", sSerialNumber
                    gpcTbl.AddToList sDToken, "DataLabel", "mxChartContainer" 'N.B:constant
                    gpcTbl.AddToList sDToken, "SrcColumnIndex", ciNONNUMVALDATACOLINDEX
                    gpcTbl.AddToList sDToken, "BuiltInShapeType", iBuiltInShapeType
                    gpcTbl.AddToList sDToken, "MapObjectType", peContainerObjType
                End If
              End If
            End If
           
            'Data token
            If .GetMapObjectType(oCtrl.Name) = peDataObjType Then
                sSerialNumber = .GetIDSerialNumber(oCtrl.Name)
                sSerialID = .SetMapObjectType(peDataObjType) & sSerialNumber
                sDToken = sDShpTypeType & sSerialID
                gpcTbl.AddNewList sDToken
                gpcTbl.AddToList sDToken, "DataShapeTypeID", sDShpTypeID
                gpcTbl.AddToList sDToken, "DataShapeTypeType", sDShpTypeType
                gpcTbl.AddToList sDToken, "SerialID", sSerialID
                gpcTbl.AddToList sDToken, "SerialNumber", sSerialNumber
                gpcTbl.AddToList sDToken, "DataLabel", oCtrl.Value
                '-- No column selected (data sheet deleted -> combos emptied) : List(-1, n) yields
                '   Null, which breaks the typed DataColumnIndexInSource below. The sentinel keeps
                '   the token (series preserved) and flags it as not used for calculations.
                If oCtrl.ListIndex < 0 Then
                    gpcTbl.AddToList sDToken, "SrcColumnIndex", ciNONNUMVALDATACOLINDEX
                Else
                    gpcTbl.AddToList sDToken, "SrcColumnIndex", oCtrl.List(oCtrl.ListIndex, peCTL_CLSTBX_COLINDX_UFDCHC_DATACOLMNINDEX)
                End If
                gpcTbl.AddToList sDToken, "BuiltInShapeType", iBuiltInShapeType
                gpcTbl.AddToList sDToken, "MapObjectType", peDataObjType
            End If
            
        Next
        
        n = n + 1
 
continueBuildLoop:
    Next
    
    End With

    
'---- Adds items to Tokens collection of each DataShapeType
    
    For Each vKey In gpcTbl.ListsKeys
        With ciDataShapeTypes(gpcTbl(vKey, "DataShapeTypeID"))
            .AddToken vKey
            With .Tokens.Item(vKey)
                'N.B. : .Parent and .TokenID are defined in mxDataShapeType.AddToken
                Set .ParentMap = .Parent.ParentMap
                .TypeID = gpcTbl(vKey, "DataShapeTypeID")
                .ShapeType = gpcTbl(vKey, "BuiltInShapeType")
                .DataLabel = gpcTbl(vKey, "DataLabel")
                .DataColumnIndexInSource = gpcTbl(vKey, "SrcColumnIndex")
                .SerialID = gpcTbl(vKey, "SerialID")
                .SerialNumber = gpcTbl(vKey, "SerialNumber")
                .IsUsedForCalculations = IIf(.DataColumnIndexInSource = ciNONNUMVALDATACOLINDEX, False, True)
                .MapObjectType = gpcTbl(vKey, "MapObjectType")
                .IsNew = True
                cpDataShapeTypeTokenTypeIDs.Add vKey, .TypeID
            End With
        End With
    Next


    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataShapeTypes.InitDTypesAndDTypeTokens", Err.Description, Erl
    
End Sub

'----------------------------------------------------------
'-- Purpose       : saves Datatypes to sheet
'-- Prerequisites : existing DataShapeTypes collection
'-- Invoked       : mxDataShapes>ModifyDataShapesChartType ; mxMap>InitDShpTypesDataDShapes,
'                   >UpdateDTypesAndDShapes
'----------------------------------------------------------
Public Sub SaveToSheet()

    On Error GoTo ErrH:

Dim mxDShpType  As mxDataShapeType
Dim gpcTbl      As gpcTable
Dim avTmp()
Dim vToken      As Variant
Dim i           As Long

    avTmp = Array("DataShapeTypeID", "ShapeType", "DataLabel", "DataColumnIndexInSource") 'N.B:table constants
    '-- The table read at load is the one rewritten : it knows the block it read, which gpcTable>ToSheet
    '   clears before writing. A new table would leave the last rows of a longer block on the sheet
    If coBackupTable Is Nothing Then Set coBackupTable = New gpcTable Else coBackupTable.Clear
    Set gpcTbl = coBackupTable
    
    With gpcTbl
        
        For i = LBound(avTmp) To UBound(avTmp): .AddNewList avTmp(i): Next
    
        For Each mxDShpType In Me
            For Each vToken In mxDShpType.Tokens
                .AddToList ceDATASHAPETYPEID, vToken.TokenID, vToken.TypeID
                .AddToList ceSHAPETYPE, vToken.TokenID, vToken.ShapeType
                .AddToList ceDATALABEL, vToken.TokenID, vToken.DataLabel
                .AddToList ceDATACOLUMNINDEXINSOURCE, vToken.TokenID, vToken.DataColumnIndexInSource
            Next
        Next
                
        Me.Parent.MapBackupSheet.SaveTableDataShapeTypes gpcTbl
    
    End With
    
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataShapeTypes.SaveToSheet", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Rebuilds the data-shape types from the backup sheet
'-- Prerequisites : a backup exists on the map backup sheet
'-- Invoked       : mxMaps>LoadMap
'-- Args          : none
'----------------------------------------------------------
Public Sub Load()

    On Error GoTo ErrH:

Dim gpcTbl              As gpcTable
Dim sDShpTypeID         As String
Dim vShapeType          As Variant
Dim vDShpTypeTokenID    As Variant

    With Me.Parent
        Set gpcTbl = .MapBackupSheet.LoadTableDataShapeTypes
        Set coBackupTable = gpcTbl          'kept : the next save rewrites this very table, and so clears its block
    End With
           
    For Each vDShpTypeTokenID In gpcTbl.RowsHeaders
        sDShpTypeID = gpcTbl(ceDATASHAPETYPEID, vDShpTypeTokenID)
        vShapeType = gpcTbl(ceSHAPETYPE, vDShpTypeTokenID)
        'Adds DataShapeType objects to collection
        If Not Me.Exists(sDShpTypeID) Then Me.AddDataShapeType sDShpTypeID, vShapeType
        'Adds DataShapeTypeTokens
        With ciDataShapeTypes(sDShpTypeID)
            .AddToken vDShpTypeTokenID
            With .Tokens.Item(vDShpTypeTokenID)
                'N.B. : .Parent and .TokenID are defined in mxDataShapeType.AddToken
                Set .ParentMap = .Parent.ParentMap
                .TypeID = sDShpTypeID
                .ShapeType = vShapeType
                .DataLabel = gpcTbl(ceDATALABEL, vDShpTypeTokenID)
                .DataColumnIndexInSource = gpcTbl(ceDATACOLUMNINDEXINSOURCE, vDShpTypeTokenID)
                .SerialID = Me.MapIDsHandler.GetIDSerialID(.TokenID)
                .SerialNumber = Me.MapIDsHandler.GetIDSerialNumber(.TokenID)
                .IsUsedForCalculations = IIf(.DataColumnIndexInSource = ciNONNUMVALDATACOLINDEX, False, True)
                .IsNew = True
                .MapObjectType = Me.MapIDsHandler.GetMapObjectType(vDShpTypeTokenID)
            End With
            Me.DataShapeTypeTokenTypeIDs.Add vDShpTypeTokenID, sDShpTypeID
        End With
    Next
    
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataShapeTypes.Load", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Clears Datatypes backup on sheet
'-- Prerequisites : none
'-- Invoked       : mxMap>RollbackDShpTypesDataDShapes, >UpdateDTypesAndDShapes
'-- Args          : none
'----------------------------------------------------------
Public Sub ClearOnSheet()

    On Error GoTo ErrH:

    Clear
    Me.Parent.MapBackupSheet.DeleteTableDataShapeTypes
    
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataShapeTypes.ClearOnSheet", Err.Description, Erl

End Sub


'/ DataShape Type functions

'----------------------------------------------------------
'-- Purpose       : Maps an Excel chart type to the corresponding DataShapeType
'-- Prerequisites : none
'-- Invoked       : Me>GetMapShapeTypeFromXlShapeType ; mxDataChart>AddSeriesToModifiedChart,
'                   >AddSeriesToNewChart, >ModifySeriesFormula, >SetChartDefaultFormatting ;
'                   mxDataSeriesLabel>DefaultLabelFormatting ; mxDataShapes>CreateNewDataShape,
'                   >ModifyDataShapes, >ModifyDataShapesChartType
'-- Args          : exlChtType = the Excel chart type
'-- Returns       : the data-shape type
'----------------------------------------------------------
Public Function GetDShapeTypeFromXlChartType(ByVal exlChtType As XlChartType) As peOBJ_MTYPES_DSHPTYPS

    On Error GoTo ErrH:

    GetDShapeTypeFromXlChartType = Me.ParentMap.Parent.MapsChartTypes.GetDataShapeTypeCategory(exlChtType)

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataShapeTypes.GetDShapeTypeFromXlChartType", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Maps an Excel shape type to the corresponding map-shape type
'-- Prerequisites : none
'-- Invoked       : Me>InitDTypesAndDTypeTokens ; mxDataShapes>ModifyDataShapesChartType ;
'                   mxUfCtrlEventsHDataChoice>DatActv
'-- Args          : iBuiltInShapeType = the Excel shape type
'-- Returns       : the map-shape type
'----------------------------------------------------------
Public Function GetMapShapeTypeFromXlShapeType(ByVal iBuiltInShapeType As Integer) As String

    On Error GoTo ErrH:

    With Me.ParentMap

    Select Case True
        Case iBuiltInShapeType = Me.ParentMap.Parent.MapsChartTypes.BuiltInShapeTypeForSectorsColor
            GetMapShapeTypeFromXlShapeType = .MapIDsHandler.SetMapShapeType(peSector, peColor)
    
        Case iBuiltInShapeType = Me.ParentMap.Parent.MapsChartTypes.DefaultBuiltinTypeForDShapeLabel
            GetMapShapeTypeFromXlShapeType = .MapIDsHandler.SetMapShapeType(peLabelShape, peLabel)
    
        Case Else
            Select Case GetDShapeTypeFromXlChartType(iBuiltInShapeType)
            Case peOBJ_MTYPES_DSHPTYP_CCLCHART
                GetMapShapeTypeFromXlShapeType = .MapIDsHandler.SetMapShapeType(peCircle, peChart)
            Case peOBJ_MTYPES_DSHPTYP_BARCHART
                GetMapShapeTypeFromXlShapeType = .MapIDsHandler.SetMapShapeType(peBar, peChart)
            Case peOBJ_MTYPES_DSHPTYP_PIECHART
                GetMapShapeTypeFromXlShapeType = .MapIDsHandler.SetMapShapeType(pePie, peChart)
            End Select
            
    End Select

    End With

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataShapeTypes.GetMapShapeTypeFromXlShapeType", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Returns the DataShapeType carrying the sector color for a given layer
'                   (matches the color built-in shape type and the layer serial)
'-- Prerequisites : none
'-- Invoked       : mxLegendShapes>ComputeItemsForLegendType, >GroupLegendTitle
'-- Args          : iSctrsLayerNbr = the sectors layer number
'-- Args          : iSctrsLayerNbr = the sectors layer number
'-- Returns       : the sector-color mxDataShapeType (Nothing if none matches)
'----------------------------------------------------------
Public Function GetSectorColorDShapeType(ByVal iSctrsLayerNbr As Integer) As mxDataShapeType
    
    On Error GoTo ErrH:

Dim mxDShpType  As mxDataShapeType
Dim sExpectedSerial As String
    
    sExpectedSerial = Me.MapIDsHandler.MakeTwoDigitsSerial(iSctrsLayerNbr)
    
    For Each mxDShpType In ciDataShapeTypes
        If mxDShpType.BuiltInShapeType = Me.ParentMap.Parent.MapsChartTypes.BuiltInShapeTypeForSectorsColor Then
            If Me.MapIDsHandler.GetIDSerialNumber(mxDShpType.InstanceUID) = sExpectedSerial Then
                Set GetSectorColorDShapeType = mxDShpType
                Exit Function
            End If
        End If
    Next
    
    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataShapeTypes.GetSectorColorDShapeType", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Returns a token of the map from its ID, whatever its type
'-- Prerequisites : none
'-- Invoked       : mxSectorsGroups>SyncCalcSettings, >WeightColumns ; mxLegendShapes>GroupCalcCaption ;
'                   mxUfCtrlEventsHFormatting2>SyncGroupCalcCombos
'-- Args          : sTokenID - the token ID
'-- Returns       : the token ; Nothing when no type holds it
'----------------------------------------------------------
Public Function GetTokenFromTokenID(ByVal sTokenID As String) As mxDataShapeTypeToken

    On Error GoTo ErrH:

Dim mxDShpType  As mxDataShapeType
Dim mxTkn       As mxDataShapeTypeToken

    For Each mxDShpType In ciDataShapeTypes
        For Each mxTkn In mxDShpType.Tokens
            If mxTkn.TokenID = sTokenID Then
                Set GetTokenFromTokenID = mxTkn
                Exit Function
            End If
        Next mxTkn
    Next mxDShpType

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataShapeTypes.GetTokenFromTokenID", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Returns the first token, in the types' order, that is used for calculations and reads
'                   the given column of the data sheet. Map>Data holds its values under that token ID : a
'                   group weight names its data column through it
'-- Prerequisites : none
'-- Invoked       : mxSectorsGroups>RepointWeights ; ufFormatting2>InitGroupCalculationComboBoxes
'-- Args          : lDataColumn - the column index in the data sheet
'-- Returns       : the token ID ; "" when no calc token reads the column
'-- N.B           : two tokens reading one column hold the same values : either weighs the same
'----------------------------------------------------------
Public Function GetTokenIDFromDataColumn(ByVal lDataColumn As Long) As String

    On Error GoTo ErrH:

Dim mxDShpType  As mxDataShapeType
Dim mxTkn       As mxDataShapeTypeToken

    For Each mxDShpType In ciDataShapeTypes
        For Each mxTkn In mxDShpType.Tokens
            If mxTkn.IsUsedForCalculations Then
                If mxTkn.DataColumnIndexInSource = lDataColumn Then
                    GetTokenIDFromDataColumn = mxTkn.TokenID
                    Exit Function
                End If
            End If
        Next mxTkn
    Next mxDShpType

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataShapeTypes.GetTokenIDFromDataColumn", Err.Description, Erl

End Function


'----------------------------------------------------------
' Events (Class)
'----------------------------------------------------------

Private Sub Class_Initialize()
   Set ciDataShapeTypes = New Collection
   Set cpDataShapeTypeTokenTypeIDs = New gpcDictionary
End Sub
