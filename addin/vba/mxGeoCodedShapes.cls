VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "mxGeoCodedShapes"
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
' Class name    : mxGeoCodedShapes
' Hierarchy     : ThisWorkbook > mxMaps > mxMap > mxGeoCodedShapes
' Purpose       : Collection of mxGeoCodedShape objects (shapes placed from lat/long coordinates)
' Depends on    : mxGeoCodedShape, mxGeoSheetTransform, mxMap, mxMapIDsHandler, mxSector, gpcDictionary, gpcTable,
'                 fmodArraysFunctions, fmodRangesFunctions
'
'------------------------------------------------------------------------------


'--------------------------------------
' Enumerations
'--------------------------------------
' Private Enum ceARR_GCDSHP_COL                                                         : columns of the geocoded-shapes source array
' Private Enum ceTBL_LSKEYS_GOBJECTS_BACKUP                                             : 1-based lists keys of the geocoded-objects backup
'--------------------------------------

'--------------------------------------
' Properties
'--------------------------------------
' Count                                 Long                                Read-Only   : geocoded shapes count
' NewEnum                               IUnknown                            Read-Only   : enumerator for For Each (hidden member)
' Item                                  Variant                             Read-Only   : by index or InstanceUID (default member ; holds mxGeoCodedShape)
' Parent                                mxMap                               Read-Write  : write-once ; parent map
' ParentMap                             mxMap                               Read-Write  : also wires MapIDsHandler
' MapIDsHandler                         mxMapIDsHandler                     Read-Only   : set through ParentMap
' ObjectsCoordinatesSheetCodeName       String                              Read-Write  : codename of the coordinates source sheet
' AreGeocodedShapesDrawn                Boolean                             Read-Write  : are the geocoded shapes drawn
'--------------------------------------

'--------------------------------------
' Methods
'--------------------------------------
' Private AddGCShape                    (ByRef oShape As Shape, ByVal sGCOLabel As String, _
'                                        Optional ByVal bShowLabel As Boolean = True) As mxGeoCodedShape : wraps one shape into a new mxGeoCodedShape
' Private Remove                        (ByVal vIndexOrInstanceUID As Variant)          : removes one shape from the collection
' Private ReleaseGeoCodedShape          (ByVal mxGCShp As mxGeoCodedShape)              : breaks one geocoded shape's reference cycles'
' Public  Clear                         ()                                              : empties the collection
' Private SaveGCShapesTableToSheet      ()                                              : persists the geocoded shapes to the backup
' Public  LoadGCShapes                  ()                                              : rebuilds the collection from the backup
' Public  DrawAllGCShapes               (ByVal bShowLabels As Boolean) As Boolean       : draws all geocoded shapes from the source
' Private DrawGCShape                   (ByRef avGcodedShapes(), _
'                                        ByVal bShowLabels As Boolean) As Boolean       : draws the geocoded shapes of a source array
' Public  ReplaceAllGCShapes            ()                                              : puts the geocoded shapes back on the map as it stands
' Public  DeleteAllObjects              ()                                              : deletes every geocoded shape on the map
' Private DeleteGCShapesFromSheet       ()                                              : deletes the geocoded shapes from the sheet in one batch
' Public  ShowLabels                    (ByVal bShow As Boolean)                        : shows/hides gobjects labels
' Public  GetObjectsCoordinatesSheetName() As String                                    : the coordinates sheet name from its codename
' Public  IsValidGeocodedSource         (ByVal sSheetCodeName As String, _
'                                        ByRef sWarningMessage As String) As Boolean    : validates a geocoded source sheet
' Public  IsValidGeocodedSourceArray    (ByRef avSource As Variant, _
'                                        ByRef sWarningMessage As String) As Boolean    : validates a geocoded source array
'--------------------------------------

Option Explicit

'----- Class instance variable
Private ciGeocodedShapes                As Collection

'----- Class properties variables
Private cpParent                        As mxMap
Private cpParentMap                     As mxMap
Private cpMapIDsHandler                 As mxMapIDsHandler
Private cpAreGeocodedShapesDrawn        As Boolean
Private cpCoordinatesSourceCodeName     As String

'----- Class variables
Private coBackupTable                   As gpcTable    'the backup table read at load, rewritten at every save (gpcTable>ToSheet clears its previous block)

'Class constants
Private Const clMAXGCOBJECTSONAMAP      As Long = 9999 'N.B: constant

'----- Class Enums
Private Enum ceARR_GCDSHP_COL
    ceARR_GCDSHP_COL_ID = 1
    ceARR_GCDSHP_COL_LABEL
    ceARR_GCDSHP_COL_LATITUDE
    ceARR_GCDSHP_COL_LONGITUDE
End Enum

Private Enum ceTBL_LSKEYS_GOBJECTS_BACKUP 'N.B: enum is 1-based as lists keys indexes in a gpcTable are 1-based
    ceLABEL = 1
    ceLATITUDE
    ceLONGITUDE
    ceTOP
    ceLEFT
End Enum


'----------------------------------------------------------
' Properties
'----------------------------------------------------------

Public Property Get NewEnum() As IUnknown
Attribute NewEnum.VB_UserMemId = -4
   Set NewEnum = ciGeocodedShapes.[_NewEnum]
End Property

''''''''''''''
' Count
''''''''''''''
Public Property Get Count() As Long
    Count = ciGeocodedShapes.Count
End Property

''''''''''''''
' Item
''''''''''''''
Public Property Get Item(ByVal vIndexOrInstanceUID As Variant) As mxGeoCodedShape
    
    On Error GoTo ErrH:
    Set Item = ciGeocodedShapes.Item(vIndexOrInstanceUID)
    Exit Property
    
ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxGeoCodedShapes.Item", Err.Description, Erl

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
' AreGeocodedShapesDrawn
''''''''''''''
Public Property Let AreGeocodedShapesDrawn(bAreGeocodedShapesDrawn As Boolean)
    cpAreGeocodedShapesDrawn = bAreGeocodedShapesDrawn
End Property

Public Property Get AreGeocodedShapesDrawn() As Boolean
    AreGeocodedShapesDrawn = cpAreGeocodedShapesDrawn
End Property

''''''''''''''
' ObjectsCoordinatesSheetCodeName
''''''''''''''
Public Property Let ObjectsCoordinatesSheetCodeName(sCoordinatesSourceCodeName As String)
    cpCoordinatesSourceCodeName = sCoordinatesSourceCodeName
End Property

Public Property Get ObjectsCoordinatesSheetCodeName() As String
    ObjectsCoordinatesSheetCodeName = cpCoordinatesSourceCodeName
End Property


'----------------------------------------------------------
' Methods
'----------------------------------------------------------

'----------------------------------------------------------
'-- Purpose       : Creates one mxGeoCodedShape from a drawn shape, wires it and registers it
'-- Prerequisites : Me>ParentMap is bound
'-- Invoked       : Me>DrawGCShape, >LoadGCShapes
'-- Args          : oShape = the drawn shape ; sGCOLabel = the geocoded object label
'                   bShowLabel = writes the label on the shape ; ignored while loading
'-- Returns       : the new mxGeoCodedShape
'-- N.B           : a hidden label goes to the model only : the shape is drawn without text and keeps none
'----------------------------------------------------------
Private Function AddGCShape(ByRef oShape As Shape, ByVal sGCOLabel As String, _
                            Optional ByVal bShowLabel As Boolean = True) As mxGeoCodedShape

    On Error GoTo ErrH:

Dim mxGCodedShp As mxGeoCodedShape

    Set mxGCodedShp = New mxGeoCodedShape


    ' Inherited properties plus .Parent
    With mxGCodedShp
        Set .Parent = Me
        Set .ParentMap = Me.ParentMap
        Set .BuiltInShapeObj = oShape
        '.Visible is true at drawing and stored in built-in object at loading
        .Placement = xlFreeFloating
        .InstanceUID = oShape.Name
        .ShapeUID = .InstanceUID
        .LayerID = Me.MapIDsHandler.GetIDDefaultLayerIDFromObjectType(mxGCodedShp)
        .Level = Me.MapIDsHandler.SetIDLevelID(peGeocodedShapesLevel)
        '-- MapShapeText properties
        With .MapShapeText
            '.Parent, .ParentMap
            Set .Parent = mxGCodedShp
            Set .ParentMap = Me.ParentMap
            '.TextBuiltInParent
            .InitTextBuiltInParent
            '.Text, .FontSize, .FontColor, .DigitsCount, .IsNumberFormatInPercent
            If Me.ParentMap.LoadingInProgress Then
                .ReloadTextAndFormatting
            ElseIf bShowLabel Then
                .Text = sGCOLabel
                .InitTextAndFormatting
            Else
                .Text = sGCOLabel
                .InitHiddenTextAndFormatting
            End If
        End With
    End With 'mxGCodedShp

    ' N.B. : own properties and Text are instantiated in DrawGCShape or Load

    ciGeocodedShapes.Add mxGCodedShp, mxGCodedShp.InstanceUID

    Set AddGCShape = mxGCodedShp

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxGeoCodedShapes.AddGCShape", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Removes one geocoded shape from the collection
'-- Prerequisites : the shape exists (fail-loud otherwise)
'-- Invoked       : none (no live caller)
'-- Args          : vIndexOrInstanceUID = index or key of the shape
'----------------------------------------------------------
Private Sub Remove(ByVal vIndexOrInstanceUID As Variant)
    
    On Error GoTo ErrH:
    
    ReleaseGeoCodedShape Item(vIndexOrInstanceUID)
    ciGeocodedShapes.Remove vIndexOrInstanceUID
    
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxGeoCodedShapes.Remove", Err.Description, Erl
    
End Sub

'----------------------------------------------------------
'-- Purpose       : Breaks every reference cycle held by one geocoded shape
'-- Prerequisites : none - a Nothing argument is a no-op
'-- Invoked       : Me>Clear, >Remove
'-- Args          : mxGCShp - the geocoded shape to release
'----------------------------------------------------------
Private Sub ReleaseGeoCodedShape(ByVal mxGCShp As mxGeoCodedShape)

    On Error GoTo ErrH:

    If mxGCShp Is Nothing Then Exit Sub

    If Not mxGCShp.MapShapeText Is Nothing Then
        Set mxGCShp.MapShapeText.Parent = Nothing       'shape <-> text cycle
        Set mxGCShp.MapShapeText.ParentMap = Nothing
    End If
    Set mxGCShp.Parent = Nothing
    Set mxGCShp.ParentMap = Nothing

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxGeoCodedShapes.ReleaseGeoCodedShape", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Empties the collection
'-- Prerequisites : none
'-- Invoked       : Me>DeleteAllObjects, >DrawGCShape ; mxMap>ReleaseMap
'-- Args          : none
'----------------------------------------------------------
Public Sub Clear()
   
    On Error GoTo ErrH:
   
Dim mxGeoCodedShape As mxGeoCodedShape
    
    For Each mxGeoCodedShape In ciGeocodedShapes
        ReleaseGeoCodedShape mxGeoCodedShape
    Next
    Set ciGeocodedShapes = New Collection
    
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxGeoCodedShapes.Clear", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Persists the geocoded shapes collection to the backup sheet
'-- Prerequisites : Me is populated
'-- Invoked       : Me>DrawAllGCShapes, >ReplaceAllGCShapes
'-- Args          : none
'-- N.B           : the cells are built in one array and loaded in one go (gpcTable>FromArrays) :
'                   one AddToList per cell is slow
'----------------------------------------------------------
Private Sub SaveGCShapesTableToSheet()

    On Error GoTo ErrH:

Dim mxGCodedShp     As mxGeoCodedShape
Dim avColumnKeys()  As Variant
Dim avRowKeys()     As Variant
Dim avValues()      As Variant
Dim lRow            As Long
Dim j               As Long

'---- The list IDs, in the order of ceTBL_LSKEYS_GOBJECTS_BACKUP 'N.B: table constants
    ReDim avColumnKeys(1 To 1, 1 To ceLEFT)
    avColumnKeys(1, ceLABEL) = "Label"
    avColumnKeys(1, ceLATITUDE) = "Latitude"
    avColumnKeys(1, ceLONGITUDE) = "Longitude"
    avColumnKeys(1, ceTOP) = "Top"
    avColumnKeys(1, ceLEFT) = "Left"

    '-- The table read at load is the one rewritten : it knows the block it read, which gpcTable>ToSheet
    '   clears before writing. A new table would leave the last rows of a longer block on the sheet
    If coBackupTable Is Nothing Then Set coBackupTable = New gpcTable Else coBackupTable.Clear

    If ciGeocodedShapes.Count = 0 Then
    '-- no row : the lists alone
        For j = 1 To UBound(avColumnKeys, 2)
            coBackupTable.AddNewList avColumnKeys(1, j)
        Next j
    Else
    '-- the cells, then one bulk load
        ReDim avRowKeys(1 To ciGeocodedShapes.Count, 1 To 1)
        ReDim avValues(1 To ciGeocodedShapes.Count, 1 To ceLEFT)
        For Each mxGCodedShp In ciGeocodedShapes
            lRow = lRow + 1
            avRowKeys(lRow, 1) = mxGCodedShp.ShapeUID
            avValues(lRow, ceLABEL) = mxGCodedShp.MapShapeText.Text
            avValues(lRow, ceLATITUDE) = mxGCodedShp.Latitude
            avValues(lRow, ceLONGITUDE) = mxGCodedShp.Longitude
            avValues(lRow, ceTOP) = mxGCodedShp.top
            avValues(lRow, ceLEFT) = mxGCodedShp.Left
        Next
        coBackupTable.FromArrays avRowKeys, avColumnKeys, avValues
    End If

    Me.Parent.MapBackupSheet.SaveTableGeocodedShapes coBackupTable

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxGeoCodedShapes.SaveGCShapesTableToSheet", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Loads ciGeoCodedShapes
'-- Prerequisites : Me>AreGeocodedShapesDrawn = True ; an ungrouped map (mxMaps>LoadMap ungroups it first)
'-- Invoked       : mxMaps>LoadMap
'-- Args          : none
'-- N.B           : the shapes are found by one sweep of the sheet : Shapes(name) scans the whole
'                   collection at every call. A shape of the backup missing from the sheet raises
'----------------------------------------------------------
Public Sub LoadGCShapes()

    On Error GoTo ErrH:
    
Dim oWSht           As Worksheet
Dim gpcTbl          As gpcTable
Dim mxGCodedShp     As mxGeoCodedShape
Dim vGcDShpID       As Variant
Dim dctSheetShapes  As gpcDictionary
Dim oShp            As Shape

    If Not Me.AreGeocodedShapesDrawn Then Exit Sub

    Set oWSht = Me.Parent.MapSheet
    Set gpcTbl = Me.Parent.MapBackupSheet.LoadTableGeocodedShapes
    Set coBackupTable = gpcTbl          'kept : the next save rewrites this very table, and so clears its block

'---- One sweep of the sheet : the geocoded shapes by name
    Set dctSheetShapes = New gpcDictionary
    For Each oShp In oWSht.Shapes
        If Me.MapIDsHandler.IsShapeAMapObject(oShp.Name) Then
            If Me.MapIDsHandler.GetMapObjectType(oShp.Name) = peGeocodedObjectObjType Then _
                dctSheetShapes.Add oShp.Name, oShp
        End If
    Next
    
'---- Loads GeocodedShapes
    For Each vGcDShpID In gpcTbl.RowsHeaders
        
        If Not dctSheetShapes.Exists(vGcDShpID) Then _
            Err.Raise peERR_ERRHDL_CODENBR_UNEXPECTEDACTION, "mxGeoCodedShapes.LoadGCShapes", _
                      "Geocoded shape of the backup missing from the sheet : " & vGcDShpID
        Set oShp = dctSheetShapes(vGcDShpID)

        '-- Creates mxGeoCodedShape objects and instantiates inherited properties plus .Parent
        Set mxGCodedShp = AddGCShape(oShp, gpcTbl(ceLABEL, vGcDShpID))
        
        '-- Reloads mxGeoCodedShape object own properties (except .Parent)
        With mxGCodedShp
            'Own properties
            .Latitude = gpcTbl(ceLATITUDE, vGcDShpID)
            .Longitude = gpcTbl(ceLONGITUDE, vGcDShpID)
            '-- the shape already stands where the table says : its geometry is recorded, not written back
            .RecordGeometry gpcTbl(ceTOP, vGcDShpID), gpcTbl(ceLEFT, vGcDShpID), _
                            .BuiltInShapeObj.Width, .BuiltInShapeObj.Height
            
        End With
    
    Next

    Exit Sub
    
ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxGeoCodedShapes.LoadGCShapes", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Draws geocoded objects according to the map projection
'-- Prerequisites : a valid geocoded source array ; the watcher suspended and the progress window
'                   scoped by the caller
'-- Invoked       : Me>DrawAllGCShapes
'-- Args          : avGcodedShapes = source array of geocoded objects with coordinates
'                   bShowLabels    = shows each object's label ; hidden, the label goes to the model only
'-- Returns       : True if all objects were drawn
'-- N.B           : the degrees -> sheet transform is mxGeoSheetTransform, calibrated once for the
'                   whole array. A point is skipped and counted, never planted, when it lies on the
'                   hidden side of the globe (its mirror ghost) or outside mxMap>GetDrawnBounds :
'                   the back frame, else the union of the drawn shapes
'-- N.B           : the screen is frozen for the loop only. The progress window counts the points ;
'                   its refresh is the cancellation checkpoint, and a cancellation goes through ErrH
'                   like an error : no half-drawn layer
'----------------------------------------------------------
Private Function DrawGCShape(ByRef avGcodedShapes(), ByVal bShowLabels As Boolean) As Boolean

    On Error GoTo ErrH:

Dim oShape                   As Shape
Dim mxGCodedShp              As mxGeoCodedShape
Dim oGeoTransform            As mxGeoSheetTransform
Dim sShapeUID                As String, sShapeLabel As String
Dim dblShapeLatitude         As Double, dblShapeLongitude As Double
Dim dblShapeTop              As Double, dblShapeLeft As Double
Dim dblShapeX                As Double, dblShapeY As Double
Dim lNotPlacedCount          As Long
Dim dblMapTop                As Double, dblMapLeft As Double, dblMapBottom As Double, dblMapRight As Double
Dim lPointCount              As Long, lPointIndex As Long
Dim sProgressText            As String
Dim bScreenUpdating          As Boolean, bScreenFrozen As Boolean
Dim i                        As Long
Const dblDFLTDIM             As Double = 5

    Set oGeoTransform = New mxGeoSheetTransform
    Set oGeoTransform.Parent = Me.Parent

'---- The map as the user sees it : a point projected outside it is not placed
    Me.Parent.GetDrawnBounds dblMapTop, dblMapLeft, dblMapBottom, dblMapRight
    
    #If mxDEBUG = 1 Then
'---- PROBE : model error measured on the drawn sectors - each sector's geographic bbox centre
'     pushed through the same transform, compared to its drawn shape's real centre
    Dim mxSctShp As mxSectorShape, mxS As mxSector, asP() As String
    Dim dblCX As Double, dblCY As Double
    Dim dblPredMinX As Double, dblPredMaxX As Double, dblRealMinX As Double, dblRealMaxX As Double
    Dim dblPredMinY As Double, dblPredMaxY As Double, dblRealMinY As Double, dblRealMaxY As Double
    Const dblBIG As Double = 1E+308
    dblPredMinX = dblBIG: dblPredMaxX = -dblBIG: dblRealMinX = dblBIG: dblRealMaxX = -dblBIG
    dblPredMinY = dblBIG: dblPredMaxY = -dblBIG: dblRealMinY = dblBIG: dblRealMaxY = -dblBIG
    For Each mxSctShp In Me.Parent.SectorShapes
        If mxSctShp.IsMain Then
        If Me.Parent.Sectors.Exists(mxSctShp.SectorParentedID) Then
            Set mxS = Me.Parent.Sectors(mxSctShp.SectorParentedID)
            If Len(mxS.Bbox) > 0 Then
                asP = Split(mxS.Bbox, ";")
                If UBound(asP) = 3 Then
                    If oGeoTransform.ProjectToSheet((Val(asP(1)) + Val(asP(3))) / 2, (Val(asP(0)) + Val(asP(2))) / 2, _
                                                    dblCX, dblCY) Then
                        If dblCX < dblPredMinX Then dblPredMinX = dblCX
                        If dblCX > dblPredMaxX Then dblPredMaxX = dblCX
                        If dblCY < dblPredMinY Then dblPredMinY = dblCY
                        If dblCY > dblPredMaxY Then dblPredMaxY = dblCY
                        With mxSctShp.BuiltInShapeObj
                            dblCX = .Left + .Width / 2: dblCY = .top + .Height / 2
                        End With
                        If dblCX < dblRealMinX Then dblRealMinX = dblCX
                        If dblCX > dblRealMaxX Then dblRealMaxX = dblCX
                        If dblCY < dblRealMinY Then dblRealMinY = dblCY
                        If dblCY > dblRealMaxY Then dblRealMaxY = dblCY
                    End If
                End If
            End If
        End If
        End If
    Next
    Debug.Print "GCFIT X pred[" & Format(dblPredMinX, "0.0") & ";" & Format(dblPredMaxX, "0.0") & _
                "] real[" & Format(dblRealMinX, "0.0") & ";" & Format(dblRealMaxX, "0.0") & "]"
    Debug.Print "GCFIT Y pred[" & Format(dblPredMinY, "0.0") & ";" & Format(dblPredMaxY, "0.0") & _
                "] real[" & Format(dblRealMinY, "0.0") & ";" & Format(dblRealMaxY, "0.0") & "]"
    #End If

'---- The loop runs with the screen frozen ; the progress window counts the points
    lPointCount = UBound(avGcodedShapes, 1) - LBound(avGcodedShapes, 1)
    sProgressText = ThisWorkbook.Maps.MapsLocalizer.GetText("UFM_UFPRGSBR_MSG_TEXT_DRAWINGINPROGRESS")
    bScreenUpdating = Application.ScreenUpdating
    Application.ScreenUpdating = False
    bScreenFrozen = True

'---- Places each geocoded object
    For i = LBound(avGcodedShapes, 1) + 1 To UBound(avGcodedShapes, 1)   'N.B: +1 -> skips headers row

        sShapeLabel = avGcodedShapes(i, ceARR_GCDSHP_COL_LABEL)
        sShapeUID = Me.MapIDsHandler.MakeGCodedShapeID(i - LBound(avGcodedShapes, 1))   'the data row's rank : 1 to n

    '-- ProgressLocal returns True only when it refreshed, the one moment the cancellation flag can
    '   have changed : the checkpoint stays under it
        lPointIndex = lPointIndex + 1
        If ThisWorkbook.Maps.ProgressLocal(lPointIndex / lPointCount, _
            sProgressText & sShapeLabel & " (" & lPointIndex & " / " & lPointCount & ")") Then
            If ThisWorkbook.Maps.OperationCancelRequested Then _
                Err.Raise peERR_ERRHDL_CODENBR_USERCANCELLED, "mxGeoCodedShapes.DrawGCShape", _
                          ThisWorkbook.Maps.MapsLocalizer.GetText("MBX_USRWARNG_MSG_TEXT_OPERATIONCANCELLED")
        End If

        dblShapeLatitude = CDbl(avGcodedShapes(i, ceARR_GCDSHP_COL_LATITUDE))
        dblShapeLongitude = CDbl(avGcodedShapes(i, ceARR_GCDSHP_COL_LONGITUDE))

    '-- an object on the hidden side of the globe, or projected outside the drawn map, is skipped and
    '   counted : placing it would be an error, and a silent disappearance would send the user looking for a city that
    '   was never drawn
        If Not oGeoTransform.ProjectToSheet(dblShapeLatitude, dblShapeLongitude, dblShapeX, dblShapeY) Then
            lNotPlacedCount = lNotPlacedCount + 1
            GoTo NextGCShape:
        End If
        If dblShapeX < dblMapLeft Or dblShapeX > dblMapRight Or _
           dblShapeY < dblMapTop Or dblShapeY > dblMapBottom Then
            lNotPlacedCount = lNotPlacedCount + 1
            GoTo NextGCShape:
        End If
        dblShapeLeft = dblShapeX - dblDFLTDIM / 2
        dblShapeTop = dblShapeY - dblDFLTDIM / 2
        Set oShape = Me.ParentMap.MapShapesDrawer.DrawMapShape( _
            peOBJ_DRAWER_SHPTYPE_AUTOSHAPE, msoShapeOval, dblShapeLeft, dblShapeTop, dblDFLTDIM, dblDFLTDIM)
        oShape.Name = sShapeUID

    '-- mxGeoCodedShape object + own properties ; the shape was just drawn at this geometry :
    '   it is recorded, not written back. A hidden label never reaches the shape
        Set mxGCodedShp = AddGCShape(oShape, sShapeLabel, bShowLabels)
        With mxGCodedShp
            .Latitude = dblShapeLatitude
            .Longitude = dblShapeLongitude
            .RecordGeometry dblShapeTop, dblShapeLeft, dblDFLTDIM, dblDFLTDIM
        End With

    '-- Text formatting ; the outline goes through the text object, so that the attributes table
    '   says what the shape shows
        With oShape
            .TextFrame.HorizontalOverflow = xlOartHorizontalOverflowOverflow
            .TextFrame.VerticalOverflow = xlOartVerticalOverflowOverflow
            .TextFrame2.WordWrap = msoFalse
        End With
        mxGCodedShp.MapShapeText.LineVisible = False

NextGCShape:
    Next i

'---- Screen back before any message
    Application.ScreenUpdating = bScreenUpdating
    bScreenFrozen = False

'---- said once, after the loop : one message per missing city would be unusable on a world map
    If lNotPlacedCount > 0 Then _
        MsgBox ThisWorkbook.Maps.MapsLocalizer.GetText("MBX_USRWARNG_MSG_TEXT_GCSHAPESNOTPLACED") & _
               " " & lNotPlacedCount, vbInformation

    DrawGCShape = True
    Exit Function

ErrH:
    '-- capture first : the clean-up below resets Err
    Dim lErrN As Long, sErrSrc As String, sErrDesc As String, lErrLine As Long
    lErrN = Err.Number: sErrSrc = Err.Source: sErrDesc = Err.Description: lErrLine = Erl
    '-- no half-drawn layer : the shapes already added, then the one drawn but not yet added
    On Error Resume Next
    DeleteGCShapesFromSheet
    Clear
    If Not oShape Is Nothing Then oShape.Delete
    If bScreenFrozen Then Application.ScreenUpdating = bScreenUpdating
    On Error GoTo 0
    fmodErrors_RaiseError lErrN, sErrSrc, "mxGeoCodedShapes.DrawGCShape", sErrDesc, lErrLine

End Function

'----------------------------------------------------------
'-- Purpose       : Draws geocoded objects
'-- Prerequisites : Me>ObjectsCoordinatesSheetCodeName ; an ungrouped map ; an empty collection
'-- Invoked       : mxUfCtrlEventsHFormatting2>GObjIns
'-- Args          : bShowLabels - shows each object's label ; hidden, the label stays in the model
'-- Returns       : True if the geocoded shapes were drawn
'-- N.B           : the run owns a progress window unless a caller already does (mxMaps>ProgressOwned) :
'                   95 % for the points, the rest for the saves. The watcher is suspended for the whole
'                   run, so its geometry caches are refreshed once, at the end
'----------------------------------------------------------
Public Function DrawAllGCShapes(ByVal bShowLabels As Boolean) As Boolean

    On Error GoTo ErrH:

Dim avGcodShapes()
Dim bOwnsProgress   As Boolean
Dim bSuspended      As Boolean

'---- Contract : an ungrouped map (the transform reads the sector shapes), an empty collection
    If Me.Parent.Grouped Then Err.Raise peERR_ERRHDL_CODENBR_UNEXPECTEDACTION, Err.Source, "Map grouped : ungroup it first"
    If Me.Count > 0 Then Err.Raise peERR_ERRHDL_CODENBR_UNEXPECTEDACTION, Err.Source, "Geocoded shapes already drawn : delete them first"

'---- Gets array of geocoded objects with coordinates
    avGcodShapes = fmodRangesFunctions.GetBlockAsArray(ActiveWorkbook.Worksheets(Me.GetObjectsCoordinatesSheetName), 1, 1)  'N.B: range constants
    If fmodArraysFunctions.IsArrayEmpty(avGcodShapes) Then Exit Function

'---- The run's progress window, and the watcher suspended for the whole run
    bOwnsProgress = Not ThisWorkbook.Maps.ProgressOwned
    '-- the segments are the owner's to declare : a caller's window keeps its own
    If bOwnsProgress Then
        ThisWorkbook.Maps.ProgressOpen ThisWorkbook.Maps.MapsLocalizer.GetText("UFM_UFPRGSBR_MSG_TITL_INPROGRESS")
        ThisWorkbook.Maps.ProgressScope 0, 0.95
    End If
    Me.Parent.MapShapes.MapShapesEventsWatch.SuspendWatching
    bSuspended = True

'---- Draws objects
    DrawAllGCShapes = DrawGCShape(avGcodShapes, bShowLabels)

    With Me
    If DrawAllGCShapes Then
        If bOwnsProgress Then _
            ThisWorkbook.Maps.ProgressScope 0.95, 1, ThisWorkbook.Maps.MapsLocalizer.GetText("UFM_UFPRGSBR_MSG_TEXT_FINALIZINGMAP")

'---- Sets Geocoded objects drawn flag
        .AreGeocodedShapesDrawn = True
        .Parent.MapBackupSheet.SaveFlagsGObjectsDrawn

'---- Saves geocoded objects table to sheet
        SaveGCShapesTableToSheet

'---- Adds GCObjects legend
        .ParentMap.LegendShapes.UpdateOneLegendType peOBJ_MTYPES_LGDTYPE_GEOCODED

'---- Adds GeocodedShapes to Map>MapShapes
        .Parent.MapShapes.Update
        .Parent.MapShapes.SaveMapShapesAttributesTable
    End If
    End With

'---- Watcher back (one refresh of its caches), window closed
    bSuspended = False
    Me.Parent.MapShapes.MapShapesEventsWatch.ResumeWatching
    If bOwnsProgress Then ThisWorkbook.Maps.ProgressClose

    Exit Function

ErrH:
    '-- capture first : the clean-up below resets Err
    Dim lErrN As Long, sErrSrc As String, sErrDesc As String, lErrLine As Long
    lErrN = Err.Number: sErrSrc = Err.Source: sErrDesc = Err.Description: lErrLine = Erl
    On Error Resume Next
    If bSuspended Then Me.Parent.MapShapes.MapShapesEventsWatch.ResumeWatching
    If bOwnsProgress Then ThisWorkbook.Maps.ProgressClose
    On Error GoTo 0
    fmodErrors_RaiseError lErrN, sErrSrc, "mxGeoCodedShapes.DrawAllGCShapes", sErrDesc, lErrLine

End Function

'----------------------------------------------------------
'-- Purpose       : Puts every geocoded shape back on its coordinates, projected on the map as it stands
'                   (moved or resized), and saves the new positions
'-- Prerequisites : an ungrouped map (the transform reads the sector shapes) ; exits when nothing is drawn
'-- Invoked       : mxUfCtrlEventsHFormatting2>GObjRep
'-- Args          : none
'-- N.B           : each shape keeps its current size and is centred on its point
'----------------------------------------------------------
Public Sub ReplaceAllGCShapes()

    On Error GoTo ErrH:

Dim mxGCodedShp     As mxGeoCodedShape
Dim oGeoTransform   As mxGeoSheetTransform
Dim dblShapeX       As Double, dblShapeY As Double

    If Me.Count = 0 Then Exit Sub
    If Me.Parent.Grouped Then Err.Raise peERR_ERRHDL_CODENBR_UNEXPECTEDACTION, Err.Source, "Map grouped : ungroup it first"

    Me.Parent.MapShapes.MapShapesEventsWatch.SuspendWatching

    Set oGeoTransform = New mxGeoSheetTransform
    Set oGeoTransform.Parent = Me.Parent

    For Each mxGCodedShp In ciGeocodedShapes
        With mxGCodedShp
            '-- a drawn object lies on the visible side : the projection does not change after drawing
            If Not oGeoTransform.ProjectToSheet(.Latitude, .Longitude, dblShapeX, dblShapeY) Then _
                Err.Raise peERR_ERRHDL_CODENBR_UNEXPECTEDACTION, Err.Source, "Drawn geocoded shape on the hidden side : " & .ShapeUID
            .Left = dblShapeX - .BuiltInShapeObj.Width / 2
            .top = dblShapeY - .BuiltInShapeObj.Height / 2
        End With
    Next

    Me.Parent.MapShapes.MapShapesEventsWatch.ResumeWatching

    SaveGCShapesTableToSheet

    Exit Sub

ErrH:
    '-- capture first : ResumeWatching below must not be what Err reports
    Dim lErrN As Long, sErrSrc As String, sErrDesc As String, lErrLine As Long
    lErrN = Err.Number: sErrSrc = Err.Source: sErrDesc = Err.Description: lErrLine = Erl
    On Error Resume Next
    Me.Parent.MapShapes.MapShapesEventsWatch.ResumeWatching
    On Error GoTo 0
    fmodErrors_RaiseError lErrN, sErrSrc, "mxGeoCodedShapes.ReplaceAllGCShapes", sErrDesc, lErrLine

End Sub

'----------------------------------------------------------
'-- Purpose       : Clears GeoCodedShapes and deletes table and resets flags on sheet
'-- Prerequisites : an ungrouped map : the deletion needs the shapes top-level
'-- Invoked       : mxUfCtrlEventsHFormatting2>GObjDel, >GObjIns
'-- Args          : none
'-- N.B           : the wait window is closed before returning : the caller may open the progress
'                   window next, and the two are never shown together
'----------------------------------------------------------
Public Sub DeleteAllObjects()

    On Error GoTo ErrH:

    If Me.Parent.Grouped Then Err.Raise peERR_ERRHDL_CODENBR_UNEXPECTEDACTION, Err.Source, "Map grouped : ungroup it first"

    ThisWorkbook.Maps.ShowOperationMessage _
        ThisWorkbook.Maps.MapsLocalizer.GetText("UFM_UFPRGSBR_MSG_TEXT_DELETINGINPROGRESS")

'---- Deletes geocoded shapes on map, in one batch
    DeleteGCShapesFromSheet

'---- Clears collection
    Clear

'---- MapShapes rebuilt at its next read : it still holds the deleted shapes
    Me.Parent.MapShapes.Update
    
'---- Sets GCOjects drawn flag to false
    Me.AreGeocodedShapesDrawn = False
    With Me.Parent.MapBackupSheet
    .SaveFlagsGObjectsDrawn

'---- Deletes backup on map
    .DeleteTableGeocodedShapes
    End With

'---- Removes GCObjects legend
    Me.ParentMap.LegendShapes.UpdateOneLegendType peOBJ_MTYPES_LGDTYPE_GEOCODED

    ThisWorkbook.Maps.CloseOperationMessage

    Exit Sub

ErrH:
    '-- capture first : the clean-up below resets Err
    Dim lErrN As Long, sErrSrc As String, sErrDesc As String, lErrLine As Long
    lErrN = Err.Number: sErrSrc = Err.Source: sErrDesc = Err.Description: lErrLine = Erl
    On Error Resume Next
    ThisWorkbook.Maps.CloseOperationMessage
    On Error GoTo 0
    fmodErrors_RaiseError lErrN, sErrSrc, "mxGeoCodedShapes.DeleteAllObjects", sErrDesc, lErrLine

End Sub

'----------------------------------------------------------
'-- Purpose       : Deletes from the map sheet the shapes of every geocoded object of the collection,
'                   in one batch ; the collection itself is left to the caller
'-- Prerequisites : an ungrouped map : the shapes are looked for at the sheet's first level
'-- Invoked       : Me>DeleteAllObjects, >DrawGCShape
'-- Args          : none
'-- N.B           : one sweep over the sheet turns the names into indexes, one Range call deletes them :
'                   a lookup by name scans the whole sheet each time
'-- N.B           : the watcher is suspended once around the batch, so its geometry caches are
'                   refreshed once, not after each shape
'-- N.B           : a shape already missing from the sheet is skipped
'----------------------------------------------------------
Private Sub DeleteGCShapesFromSheet()

    On Error GoTo ErrH:

Dim dctWanted       As gpcDictionary
Dim mxGCodedShp     As mxGeoCodedShape
Dim oShp            As Shape
Dim avIndexes()     As Variant
Dim lIndex          As Long
Dim lFound          As Long
Dim bSuspended      As Boolean

    If ciGeocodedShapes.Count = 0 Then Exit Sub

'---- The names to delete
    Set dctWanted = New gpcDictionary
    For Each mxGCodedShp In ciGeocodedShapes
        dctWanted(mxGCodedShp.ShapeUID) = True
    Next
    ReDim avIndexes(1 To dctWanted.Count)

'---- One sweep over the sheet : names -> indexes
    For Each oShp In Me.Parent.MapSheet.Shapes
        lIndex = lIndex + 1
        If dctWanted.Exists(oShp.Name) Then
            lFound = lFound + 1
            avIndexes(lFound) = lIndex
        End If
    Next
    If lFound = 0 Then Exit Sub
    ReDim Preserve avIndexes(1 To lFound)

'---- One deletion, the watcher suspended around it
    Me.Parent.MapShapes.MapShapesEventsWatch.SuspendWatching
    bSuspended = True
    Me.Parent.MapSheet.Shapes.Range(avIndexes).Delete
    bSuspended = False
    Me.Parent.MapShapes.MapShapesEventsWatch.ResumeWatching

    Exit Sub

ErrH:
    '-- capture first : ResumeWatching below must not be what Err reports
    Dim lErrN As Long, sErrSrc As String, sErrDesc As String, lErrLine As Long
    lErrN = Err.Number: sErrSrc = Err.Source: sErrDesc = Err.Description: lErrLine = Erl
    On Error Resume Next
    If bSuspended Then Me.Parent.MapShapes.MapShapesEventsWatch.ResumeWatching
    On Error GoTo 0
    fmodErrors_RaiseError lErrN, sErrSrc, "mxGeoCodedShapes.DeleteGCShapesFromSheet", sErrDesc, lErrLine

End Sub

'----------------------------------------------------------
'-- Purpose       : Shows or hides the label of every geocoded shape ; a hidden label stays in the model
'-- Prerequisites : none - nothing drawn is a no-op
'-- Invoked       : mxUfCtrlEventsHFormatting2>GObjLbl
'-- Args          : bShow - shows the labels
'-- N.B           : the shown state is each shape's TextVisible, saved in the attributes table : a
'                   reloaded map keeps it (mxMapShapeText>ReloadTextAndFormatting)
'-- N.B           : the TextRange is bound again first : a map grouped and ungrouped since the drawing
'                   holds new shape objects
'-- N.B           : a shown label gets the model's font : a label hidden since the drawing never had
'                   one on the shape
'----------------------------------------------------------
Public Sub ShowLabels(ByVal bShow As Boolean)

    On Error GoTo ErrH:

Dim mxGCodedShp     As mxGeoCodedShape
Dim bSuspended      As Boolean
Dim bScreenUpdating As Boolean, bScreenFrozen As Boolean

    If Me.Count = 0 Then Exit Sub

    Me.Parent.MapShapes.MapShapesEventsWatch.SuspendWatching
    bSuspended = True
    bScreenUpdating = Application.ScreenUpdating
    Application.ScreenUpdating = False
    bScreenFrozen = True

    For Each mxGCodedShp In ciGeocodedShapes
        mxGCodedShp.MapShapeText.InitTextBuiltInParent
        mxGCodedShp.DisplayText bShow
        If bShow Then
            With mxGCodedShp.MapShapeText
                .FontSize = .FontSize
                .FontColor = .FontColor
            End With
        End If
    Next mxGCodedShp

    Application.ScreenUpdating = bScreenUpdating
    bScreenFrozen = False
    Me.Parent.MapShapes.MapShapesEventsWatch.ResumeWatching
    bSuspended = False

    Me.Parent.MapShapes.SaveMapShapesAttributesTable

    Exit Sub

ErrH:
    '-- capture first : the clean-up below resets Err
    Dim lErrN As Long, sErrSrc As String, sErrDesc As String, lErrLine As Long
    lErrN = Err.Number
    sErrSrc = Err.Source
    sErrDesc = Err.Description
    lErrLine = Erl
    On Error Resume Next
    If bScreenFrozen Then Application.ScreenUpdating = bScreenUpdating
    If bSuspended Then Me.Parent.MapShapes.MapShapesEventsWatch.ResumeWatching
    On Error GoTo 0
    fmodErrors_RaiseError lErrN, sErrSrc, "mxGeoCodedShapes.ShowLabels", sErrDesc, lErrLine

End Sub

'----------------------------------------------------------
'-- Purpose       : Gets GCObjects coordinates sheet name from codename
'-- Prerequisites : Me>ObjectsCoordinatesSheetCodeName
'-- Invoked       : Me>DrawAllGCShapes ; ufFormatting2>GeocodingButtonVisibility
'-- Args          : none
'-- Returns       : ObjectsCoordinatesSheetName
'----------------------------------------------------------
Public Function GetObjectsCoordinatesSheetName() As String

    On Error GoTo ErrH:

    GetObjectsCoordinatesSheetName = _
      ThisWorkbook.Maps.MapsSheets.GetSheetNameFromCodeName(ActiveWorkbook, Me.ObjectsCoordinatesSheetCodeName)
    
    Exit Function
    
ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxGeoCodedShapes.GetObjectsCoordinatesSheetName", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Tests whether the designated source (by codename) qualifies as a
'                   geocoded-objects source
'-- Prerequisites : none
'-- Invoked       : mxUfCtrlEventsHFormatting2>GObjIns
'-- Args          : sSheetCodeName = source sheet codename ;
'                   sWarningMessage = ByRef i18n key of the failed control
'-- Returns       : True if the designated sheet meets the geocoded criteria
'----------------------------------------------------------
Public Function IsValidGeocodedSource( _
    ByVal sSheetCodeName As String, _
    ByRef sWarningMessage As String) As Boolean

    On Error GoTo ErrH:

Dim sSheetName  As String
Dim avSource()  As Variant

    IsValidGeocodedSource = False
    sWarningMessage = vbNullString

    '-- Control : a source must be designated
    If sSheetCodeName = vbNullString Then
        sWarningMessage = "MBX_USRWARNG_MSG_TEXT_NOSOURCESELECTED"
        Exit Function
    End If

    '-- Control : designated sheet must still exist (GetSheetNameFromCodeName
    '   raises when missing, so resolve under a local trap)
    On Error Resume Next
    sSheetName = ThisWorkbook.Maps.MapsSheets.GetSheetNameFromCodeName(ActiveWorkbook, sSheetCodeName)
    On Error GoTo ErrH:
    If sSheetName = vbNullString Then
        sWarningMessage = "MBX_USRWARNG_MSG_TEXT_PREVIOUSSHEETNOTFOUND"
        Exit Function
    End If

    avSource = fmodRangesFunctions.GetBlockAsArray(ActiveWorkbook.Worksheets(sSheetName), 1, 1)  'N.B: range constants
    IsValidGeocodedSource = IsValidGeocodedSourceArray(avSource, sWarningMessage)

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxGeoCodedShapes.IsValidGeocodedSource", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Tests a candidate source array against the geocoded layout
'-- Prerequisites : none
'-- Invoked       : Me>IsValidGeocodedSource ; xdevRubberduckTests (9 procedures)
'-- Args          : candidate 2D array ; ByRef i18n key of the failed control
'-- Returns       : True if the array meets the geocoded-source criteria
'-- Instantiates  : sWarningMessage = the i18n key of the first failed control
'-- N.B           : the row ceiling is the one of the geocoded-shape serial (mxMapIDsHandler>MakeGCodedShapeID) :
'                   a longer sheet is refused here, before any drawing
'----------------------------------------------------------
Public Function IsValidGeocodedSourceArray( _
    ByRef avSource As Variant, _
    ByRef sWarningMessage As String) As Boolean

    On Error GoTo ErrH:

Dim lFirstRow   As Long, lLastRow As Long
Dim lFIRSTCOL   As Long, lColsCount As Long
Dim i           As Long
Dim vLat        As Variant, vLong As Variant

    IsValidGeocodedSourceArray = False
    sWarningMessage = vbNullString

    '-- Control 1 : must be a populated 2D array
    If Not IsArray(avSource) Then
        sWarningMessage = "MBX_USRWARNG_MSG_TEXT_SOURCEEMPTY"
        Exit Function
    End If
    If fmodArraysFunctions.IsArrayEmpty(avSource) Then
        sWarningMessage = "MBX_USRWARNG_MSG_TEXT_SOURCEEMPTY"
        Exit Function
    End If

    On Error Resume Next
    lFIRSTCOL = LBound(avSource, 2)                     ' both fail silently if not 2D,
    lColsCount = UBound(avSource, 2) - lFIRSTCOL + 1    ' leaving lColsCount = 0
    On Error GoTo ErrH:

    '-- Control 2 : dedicated tab layout, at least 4 columns
    If lColsCount < 4 Then
        sWarningMessage = "MBX_USRWARNG_MSG_TEXT_SOURCECOLUMNS"
        Exit Function
    End If

    '-- Control 3 : at least one data row below the headers row
    lFirstRow = LBound(avSource, 1)
    lLastRow = UBound(avSource, 1)
    If lLastRow - lFirstRow < 1 Then
        sWarningMessage = "MBX_USRWARNG_MSG_TEXT_SOURCENODATA"
        Exit Function
    End If

    '-- Control 4 : no more data rows than the geocoded-shape serial can number
    If lLastRow - lFirstRow > clMAXGCOBJECTSONAMAP Then
        sWarningMessage = "MBX_USRWARNG_MSG_TEXT_SOURCETOOMANYROWS"
        Exit Function
    End If

    '-- Controls 5-7 : per data row, ID present and lat/long numeric and in range
    For i = lFirstRow + 1 To lLastRow                  ' skips headers row
        If Len(Trim$(CStr(avSource(i, lFIRSTCOL + ceARR_GCDSHP_COL_ID - 1)))) = 0 Then
            sWarningMessage = "MBX_USRWARNG_MSG_TEXT_SOURCEMISSINGID"
            Exit Function
        End If
        vLat = avSource(i, lFIRSTCOL + ceARR_GCDSHP_COL_LATITUDE - 1)
        If Not IsNumeric(vLat) Then
            sWarningMessage = "MBX_USRWARNG_MSG_TEXT_SOURCEBADLATITUDE"
            Exit Function
        End If
        If CDbl(vLat) < -90 Or CDbl(vLat) > 90 Then
            sWarningMessage = "MBX_USRWARNG_MSG_TEXT_SOURCEBADLATITUDE"
            Exit Function
        End If
        vLong = avSource(i, lFIRSTCOL + ceARR_GCDSHP_COL_LONGITUDE - 1)
        If Not IsNumeric(vLong) Then
            sWarningMessage = "MBX_USRWARNG_MSG_TEXT_SOURCEBADLONGITUDE"
            Exit Function
        End If
        If CDbl(vLong) < -180 Or CDbl(vLong) > 180 Then
            sWarningMessage = "MBX_USRWARNG_MSG_TEXT_SOURCEBADLONGITUDE"
            Exit Function
        End If
    Next

    IsValidGeocodedSourceArray = True

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxGeoCodedShapes.IsValidGeocodedSourceArray", Err.Description, Erl

End Function

'----------------------------------------------------------
' Events (Class)
'----------------------------------------------------------

Private Sub Class_Initialize()
   Set ciGeocodedShapes = New Collection
End Sub
