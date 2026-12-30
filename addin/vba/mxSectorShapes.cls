VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "mxSectorShapes"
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
' Class name    : mxSectorShapes
' Hierarchy     : ThisWorkbook > mxMaps > mxMap > mxSectorShapes
' Purpose       : Collection of mxSectorShape objects
' Depends on    : mxSectorShape, mxSector, mxMap, mxMapIDsHandler, gpcSortableList, gpcDictionary
'
'------------------------------------------------------------------------------


'--------------------------------------
' Properties
'--------------------------------------
' Count                                 Long                                Read-Only   : sector shapes count
' NewEnum                               IUnknown                            Read-Only   : enumerator for For Each (hidden member)
' Item                                  mxSectorShape                       Read-Only   : by index or InstanceUID (default member)
' Parent                                mxMap                               Read-Write  : write-once
' ParentMap                             mxMap                               Read-Write  : also wires MapIDsHandler
' MapIDsHandler                         mxMapIDsHandler                     Read-Only   : set through ParentMap
'--------------------------------------

'--------------------------------------
' Methods
'--------------------------------------
' Public  AddSectorShape                (ByRef oShape As Shape) As mxSectorShape        : wraps one shape into a new mxSectorShape
' Public  RenameSectorShapes            (ByVal dctOldToNew As gpcDictionary)            : renames a set of sector shapes : UID, group, Excel name, collection key
' Public  Remove                        (ByVal vIndexOrInstanceUID As Variant)          : unparents and removes one shape
' Private ReleaseSectorShape            (ByVal mxSctShp As mxSectorShape)               : breaks one sector shape's reference cycles
' Public  Clear                         ()                                              : unparents all and resets the collection
' Public  Load                          ()                                              : rebuilds the collection from the sheet shapes
' Public  LoadSectorsLayersCount        ()                                              : derives Map>SectorsLayersCount from the shapes
' Public  CreateAllSectorShapes         ()                                              : draws every sector shape and registers it
' Private InitSectorShapeFormatting     (ByRef oShape As Shape)                         : sets a shape's base fill / line features
' Public  SetSctShapesFontColor         (ByRef oCtrl As MSForms.control)                : sets the font color of a level's shapes
' Public  SetSctShapesFontSize          (ByRef oCtrl As MSForms.control)                : sets the font size of a level's shapes
' Public  SetSctShapesValueFontSize     (ByRef oCtrl As MSForms.control)                : sets the value font size of a layer's shapes at a level
' Public  SetSctShapesValueFontColor    (ByRef oCtrl As MSForms.control)                : sets the value font color of a layer's shapes at a level
' Public  SetSctShapesLineColor         (ByRef oCtrl As MSForms.control) As Boolean     : sets the line color and transparency of a level's shapes
'
'--------------------------------------

Option Explicit

'----- Class instance variable
Private ciSectorShapes              As Collection

'----- Class properties variables
Private cpParent                    As mxMap
Private cpParentMap                 As mxMap
Private cpMapIDsHandler             As mxMapIDsHandler

'----- Class constants
Private Const clSCTLINECOLOR        As Long = 4210752   'N.B: constant ; default outline of a sector : dark grey, RGB(64, 64, 64)


'----------------------------------------------------------
' Properties
'----------------------------------------------------------

Public Property Get Count() As Long
    Count = ciSectorShapes.Count
End Property

Public Property Get NewEnum() As IUnknown
Attribute NewEnum.VB_UserMemId = -4
    Set NewEnum = ciSectorShapes.[_NewEnum]
End Property

Public Property Get Item(ByVal vIndexOrInstanceUID As Variant) As mxSectorShape
Attribute Item.VB_UserMemId = 0
    Set Item = ciSectorShapes.Item(vIndexOrInstanceUID)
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


'----------------------------------------------------------
' Methods
'----------------------------------------------------------

'----------------------------------------------------------
'-- Purpose       : Initiates mxSectorShape properties and adds new mxSectorShape to collection
'-- Prerequisites : ParentMap
'-- Invoked       : Me>CreateAllSectorShapes, >Load
'-- Args          : buil-in shape object drawn previously or preexisting
'-- Returns       : new mxSectorShape
'----------------------------------------------------------
Public Function AddSectorShape(ByRef oShape As Shape) As mxSectorShape
   
    On Error GoTo ErrH:
   
Dim mxSctShp    As mxSectorShape
Dim mxMpIDsHdlr As mxMapIDsHandler
    
    Set mxMpIDsHdlr = Me.MapIDsHandler
    Set mxSctShp = New mxSectorShape

'---- Sets SectorShapes properties except MapShapeText properties
    
    With mxSctShp
        
    '-- MapShape inherited properties plus .ParentMap and .Parent
        Set .BuiltInShapeObj = oShape
        '.Visible is true at drawing and stored in built-in object at loading
        .Placement = xlFreeFloating
        .InstanceUID = .BuiltInShapeObj.Name
        .ShapeUID = .InstanceUID
        .LayerID = mxMpIDsHdlr.GetIDLayerID(.ShapeUID)
        .Level = mxMpIDsHdlr.GetLvlFromID(.ShapeUID)
        Set .Parent = Me
        Set .ParentMap = Me.ParentMap
        
        
    '-- Own properties except .Parent
        If .Level = Val(mxMpIDsHdlr.SetIDLevelID(peLevel0)) Then
            .SectorParentedID = mxMpIDsHdlr.GetIDGroupID(.ShapeUID)
        Else
            .SectorParentedID = mxMpIDsHdlr.GetIDParentedIDFromGroupedID(.ShapeUID, .Level)
        End If
        .SerialID = mxMpIDsHdlr.GetIDSectorSerialID(.ShapeUID)
        .GroupID = mxMpIDsHdlr.GetIDGroupID(.ShapeUID)
        .IsMain = (.SerialID = mxMpIDsHdlr.SetMainSectorsSerialID)
        .ParentSectorParentedID = mxMpIDsHdlr.GetIDParentSectorParentedIDFromParentedID(.SectorParentedID, Val(.Level))
        .SectorsLayerNumber = mxMpIDsHdlr.GetIDSectorsLayerNumber(.ShapeUID)
        'N.B: default values for sector text visible
        If Not Me.ParentMap.LoadingInProgress Then
            .IsLabelVisibleInShape = False
            .IsValueVisibleInShape = False
        Else
            .IsLabelVisibleInShape = Me.ParentMap.MapShapes.MapShapesAttributesTable(peTBL_MSHPATTS_ISSCTLABLVISIBLE, .InstanceUID)
            .IsValueVisibleInShape = Me.ParentMap.MapShapes.MapShapesAttributesTable(peTBL_MSHPATTS_ISSCTVLUEVISIBLE, .InstanceUID)
            '-- an older map has no such columns : empty reads as long label, default font (mxSectorShape>ApplyPartFonts)
            .LabelSetting = Me.ParentMap.MapShapes.MapShapesAttributesTable(peTBL_MSHPATTS_SCTLABELSETTING, .InstanceUID)
            .ValueFontSize = Me.ParentMap.MapShapes.MapShapesAttributesTable(peTBL_MSHPATTS_SCTVALUEFONTSIZE, .InstanceUID)
            .ValueFontColor = Me.ParentMap.MapShapes.MapShapesAttributesTable(peTBL_MSHPATTS_SCTVALUEFONTCOLOR, .InstanceUID)
        End If

 '---- Adds SectorShape to collection
    ciSectorShapes.Add mxSctShp, mxSctShp.InstanceUID
         
'-- Sets MapShapeText properties
'   Must occur after adding SectorShape to collection as initializing SectoShape text calls SectorShapes
        With .MapShapeText
            '.Parent, .ParentMap
            Set .Parent = mxSctShp
            Set .ParentMap = Me.ParentMap
            '.TextBuiltInParent
            .InitTextBuiltInParent
            '.Text, .FontSize, .FontColor, .DigitsCount, .IsNumberFormatInPercent
            If Me.ParentMap.LoadingInProgress Then .ReloadTextAndFormatting Else .InitTextAndFormatting
        End With
        
    End With
     
 '---- Defines function and exits
    Set AddSectorShape = mxSctShp
    
    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxSectorShapes.AddSectorShape", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Renames a set of sector shapes : UID, group, Excel name and collection key - the
'                   collection is rebuilt once, in its order
'-- Prerequisites : dctOldToNew maps current InstanceUIDs (its keys) to new ones (its items) ; a new UID
'                   is the former one under another group prefix
'-- Invoked       : mxSectorsGroups>RenameSectorLevelObjects
'-- Args          : dctOldToNew - old InstanceUID -> new InstanceUID ; a shape absent from it keeps its name
'-- N.B           : a Collection cannot rename a key : setting .InstanceUID alone would leave the shape
'                   under its previous key, and every later lookup by its name would raise
'-- N.B           : Fail-loud : a name of dctOldToNew that is not in the collection raises - after the
'                   renames, which the caller has made safe by renaming the attributes table first
'----------------------------------------------------------
Public Sub RenameSectorShapes(ByVal dctOldToNew As gpcDictionary)

    On Error GoTo ErrH:

Dim cRenamed    As Collection
Dim mxSctShp    As mxSectorShape
Dim sNewUID     As String
Dim lRenamed    As Long

    Set cRenamed = New Collection
    For Each mxSctShp In ciSectorShapes
        If dctOldToNew.Exists(mxSctShp.InstanceUID) Then
            sNewUID = dctOldToNew.Item(mxSctShp.InstanceUID)
            With mxSctShp
                .InstanceUID = sNewUID
                .ShapeUID = sNewUID
                .GroupID = Me.MapIDsHandler.GetIDGroupID(sNewUID)
                .BuiltInShapeObj.Name = sNewUID
            End With
            lRenamed = lRenamed + 1
        End If
        cRenamed.Add mxSctShp, mxSctShp.InstanceUID
    Next mxSctShp
    Set ciSectorShapes = cRenamed

    If lRenamed <> dctOldToNew.Count Then _
        Err.Raise peERR_ERRHDL_CODENBR_UNEXPECTEDACTION, "mxSectorShapes.RenameSectorShapes", _
                  dctOldToNew.Count & " sector shapes to rename, " & lRenamed & " found"

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxSectorShapes.RenameSectorShapes", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Unparents and removes one sector shape from the collection
'-- Prerequisites : the shape exists (fail-loud otherwise)
'-- Invoked       : -
'-- Args          : vIndexOrInstanceUID = index or key of the shape
'----------------------------------------------------------
Public Sub Remove(ByVal vIndexOrInstanceUID As Variant)
    
    On Error GoTo ErrH:
    
    ReleaseSectorShape Item(vIndexOrInstanceUID)
    ciSectorShapes.Remove vIndexOrInstanceUID

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxSectorShapes.Remove", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Breaks every reference cycle held by one sector shape, so that dropping
'                   it from the collection actually destroys it
'-- Prerequisites : none - a Nothing argument is a no-op
'-- Invoked       : Me>Clear, >Remove
'-- Args          : mxSctShp - the sector shape to release
'-- N.B           : shape and text hold each other (wired in AddSectorShape), and the shape
'                   holds ParentMap : one orphan pins the whole map graph. Single point of
'                   truth - Clear and Remove were twins, and only Clear was right
'----------------------------------------------------------
Private Sub ReleaseSectorShape(ByVal mxSctShp As mxSectorShape)

    On Error GoTo ErrH:

    If mxSctShp Is Nothing Then Exit Sub

    If Not mxSctShp.MapShapeText Is Nothing Then
        Set mxSctShp.MapShapeText.Parent = Nothing      'shape <-> text cycle
        Set mxSctShp.MapShapeText.ParentMap = Nothing
    End If
    Set mxSctShp.Parent = Nothing
    Set mxSctShp.ParentMap = Nothing

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxSectorShapes.ReleaseSectorShape", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Unparents every sector shape and resets the collection
'-- Prerequisites : none
'-- Invoked       : mxMap>ReleaseMap
'-- Args          : none
'----------------------------------------------------------
Public Sub Clear()
 
    On Error GoTo ErrH:
 
Dim mxShp As mxSectorShape
    
    For Each mxShp In ciSectorShapes
        ReleaseSectorShape mxShp
    Next
    Set ciSectorShapes = New Collection 'Deletes descending bounds
    
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxSectorShapes.Clear", Err.Description, Erl
    
End Sub

'----------------------------------------------------------
'-- Purpose       : Rebuilds the collection by scanning the map sheet for sector shapes
'-- Prerequisites : Me>Parent>MapSheet holds the drawn shapes
'-- Invoked       : mxMaps>LoadMap
'-- Args          : none
'----------------------------------------------------------
Public Sub Load()

    On Error GoTo ErrH:

Dim oShp  As Shape

    For Each oShp In Me.Parent.MapSheet.Shapes
        With Me.MapIDsHandler
        If .IsShapeAMapObject(oShp.Name) And .IsType(oShp.Name, peSector, peShape) Then
            Me.AddSectorShape oShp
        End If
        End With
    Next

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxSectorShapes.Load", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : reloads Map>SectorsLayersCount
'-- Prerequisites : SectorShapes must have been loaded
'-- Invoked       : mxMaps>LoadMap
'-- Args          : none
'----------------------------------------------------------
Public Sub LoadSectorsLayersCount()

    On Error GoTo ErrH:

Dim mSShp     As mxSectorShape
Dim dctLayers As gpcDictionary

    Set dctLayers = New gpcDictionary
    For Each mSShp In Me.Parent.SectorShapes
        dctLayers(Me.MapIDsHandler.GetIDSectorsLayerNumber(mSShp.ShapeUID)) = 1
    Next

    Me.Parent.SectorsLayersCount = dctLayers.Count

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxSectorShapes.LoadSectorsLayersCount", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : draws SectorShapes on sheet, adds it to collection and defines properties
'-- Prerequisites : ParentMap, Me.Parent.SectorsLayersCount and Me.Parent.Sectors must be initalized
'-- Invoked       : mxMap>DrawMap
'-- Args          : none
'----------------------------------------------------------
Public Sub CreateAllSectorShapes()

    On Error GoTo ErrH:

Dim oShape              As Shape
Dim mxSct               As mxSector
Dim mxSctShp            As mxSectorShape
Dim avOneSectrFreeforms()
Dim avTargetSctShps()
Dim sShapeUID           As String
Dim sLvl                As String
Dim lMaxPoints          As Long
Dim bIsMainDefined      As Boolean
Dim dblAnchorX          As Double, dblAnchorY As Double
Dim iSctIndex           As Integer, iSctCount As Integer
Dim iSctrsLayerNbr      As Integer
Dim i                   As Long
'Sector array constants
Const iSCTSHAPE         As Integer = 1 'built-in shape
Const iSCTPARENTEDID    As Integer = 2 'sector parented ID
'Target array columns constants
Const iBUILTINSHAPE     As Integer = 0
Const iLAYERID          As Integer = 1
Const iLEVEL            As Integer = 2
Const iSECTORPARENTEDID As Integer = 3
Const iSHPPOINTSCNT     As Integer = 4


    #If mxDEBUG Then
    Dim dblDraw As Double, dblFmt As Double, dblAdd As Double, dblStep As Double
    #End If

'---- Progress window : the caller owns one during a draw, and this step only drives it. Opened
'     here only when this procedure runs alone
    Dim sProgressText   As String
    Dim bOwnsProgress   As Boolean
    sProgressText = ThisWorkbook.Maps.MapsLocalizer.GetText("UFM_UFPRGSBR_MSG_TEXT_DRAWINGINPROGRESS")
    bOwnsProgress = Not ThisWorkbook.Maps.ProgressOwned
    If bOwnsProgress Then
        ThisWorkbook.Maps.ProgressOpen sProgressText
        ThisWorkbook.Maps.ProgressScope 0, 1, sProgressText
    End If

'---- Sets procedure basic variables
    iSctCount = Me.Parent.Sectors.Count
    iSctrsLayerNbr = Me.Parent.SectorsLayersCount 'N.B. : = 1 at map drawing


    For Each mxSct In Me.Parent.Sectors

'---- Draws SectorShapes
'        '-- Drawing
        #If mxDEBUG Then
        dblStep = xdevNow
        #End If
        '-- the anchor point is computed on the very path drawn ; mxMap>DrawMap saves the sectors after
        avOneSectrFreeforms = Me.Parent.MapShapesDrawer.DrawFreeForm(mxSct.ParentedID, , True, dblAnchorX, dblAnchorY, True)
        mxSct.SetSvgAnchorPoint dblAnchorX, dblAnchorY
        #If mxDEBUG Then
        dblDraw = dblDraw + xdevNow - dblStep
        #End If
        
        '-- ProgressBar. ProgressLocal throttles and returns True only when it refreshed, i.e.
        '   only when its DoEvents yielded - which is the only moment the cancellation flag can
        '   have changed. The checkpoint therefore stays inside the throttle, as before
        iSctIndex = iSctIndex + 1
        If ThisWorkbook.Maps.ProgressLocal(iSctIndex / iSctCount, _
            sProgressText & mxSct.GetLabel & " (" & iSctIndex & " / " & iSctCount & ")") Then
        If ThisWorkbook.Maps.OperationCancelRequested Then _
          Err.Raise peERR_ERRHDL_CODENBR_USERCANCELLED, "mxSectorShapes.CreateAllSectorShapes", _
                      ThisWorkbook.Maps.MapsLocalizer.GetText("MBX_USRWARNG_MSG_TEXT_OPERATIONCANCELLED")
        End If

'---- Adds each SectorShape of a given Sector to SectorShapes collection and instantiates SectorShape properties

        #If mxDEBUG Then
        dblStep = xdevNow
        #End If

        ReDim avTargetSctShps(0 To 0, iBUILTINSHAPE To iSHPPOINTSCNT)
        bIsMainDefined = False
        lMaxPoints = 0

        For i = LBound(avOneSectrFreeforms, 1) To UBound(avOneSectrFreeforms, 1)
         'Increments avTargetSctShps upper bound
            If i > LBound(avOneSectrFreeforms, 1) Then fmodArraysFunctions.Redim2DDim1 avTargetSctShps, 1
         'Sets Shape
            Set oShape = avOneSectrFreeforms(i, iSCTSHAPE)
         'Formats shape main physical features
            InitSectorShapeFormatting oShape
         'Makes id
            Dim sSctrID As String
            sSctrID = avOneSectrFreeforms(i, iSCTPARENTEDID)
            sShapeUID = Me.MapIDsHandler.MakeSectorShapeID( _
                sSctrID, Me.ParentMap.Sectors(sSctrID).GroupID, Me.ParentMap.Sectors(sSctrID).Level, i, iSctrsLayerNbr)
            oShape.Name = sShapeUID
         'Stores shape main features in avTargetSctShps
            Set avTargetSctShps(UBound(avTargetSctShps, 1), iBUILTINSHAPE) = oShape
            avTargetSctShps(UBound(avTargetSctShps, 1), iLAYERID) = Me.MapIDsHandler.GetIDLayerID(sShapeUID) 'layerID
            sLvl = Me.MapIDsHandler.GetLvlFromID(sShapeUID)
            avTargetSctShps(UBound(avTargetSctShps, 1), iLEVEL) = sLvl 'level
            If sLvl = Val(Me.MapIDsHandler.SetIDLevelID(peLevel0)) Then
                avTargetSctShps(UBound(avTargetSctShps, 1), iSECTORPARENTEDID) = Me.MapIDsHandler.GetIDGroupID(sShapeUID) 'SectorParentedID
            Else
                avTargetSctShps(UBound(avTargetSctShps, 1), iSECTORPARENTEDID) = Me.MapIDsHandler.GetIDParentedIDFromGroupedID(sShapeUID, sLvl) 'SectorParentedID
            End If
         'Nodes.Count is a COM round trip on a collection object : read once, used three times
            Dim lNodes As Long
            lNodes = oShape.Nodes.Count
            avTargetSctShps(UBound(avTargetSctShps, 1), iSHPPOINTSCNT) = lNodes
         'Registers count of points of main SectorShape for processed Sector
            If lNodes > lMaxPoints Then
                lMaxPoints = lNodes
            End If
        Next i

        #If mxDEBUG Then
        dblFmt = dblFmt + xdevNow - dblStep
        #End If

    '-- Adds shape to SectorShapes collection and instantiates all properties
        'Sets main SectorShape final ShapeUID for sector being processed in loop
        For i = LBound(avTargetSctShps, 1) To UBound(avTargetSctShps, 1)
            Set oShape = avTargetSctShps(i, iBUILTINSHAPE)
            '- Renames SectorShape if it is the main shape for sector
            If bIsMainDefined = False Then
            If avTargetSctShps(i, iSHPPOINTSCNT) = lMaxPoints Then
                sShapeUID = Me.MapIDsHandler.MakeMainSectorShapeID( _
                    Me.ParentMap.Sectors(avTargetSctShps(i, iSECTORPARENTEDID)).GroupedID, _
                    avTargetSctShps(i, iLAYERID), _
                    avTargetSctShps(i, iLEVEL), _
                    iSctrsLayerNbr)
                oShape.Name = sShapeUID
                bIsMainDefined = True
            End If
            End If
        ' Adds shapes and instantiates properties
'''''            Set mxSctShp = Me.AddSectorShape(oShape)
        
        #If mxDEBUG Then
        dblStep = xdevNow
        #End If
            Set mxSctShp = Me.AddSectorShape(oShape)
        #If mxDEBUG Then
        dblAdd = dblAdd + xdevNow - dblStep
        #End If
        
        Next

    '-- Resets avTargetSctShps
        Erase avTargetSctShps

    Next


'---- Adds DataShapes to Map>MapShapes
    Me.Parent.MapShapes.Update


    #If mxDEBUG Then
    Debug.Print "  DrawFreeForm      " & Format$(dblDraw, "0.00") & " s"
    Debug.Print "  format + IDs      " & Format$(dblFmt, "0.00") & " s"
    Debug.Print "  AddSectorShape    " & Format$(dblAdd, "0.00") & " s"
    #End If


'---- Closes the window only if this procedure opened it
    If bOwnsProgress Then ThisWorkbook.Maps.ProgressClose


    Exit Sub

ErrH:
    Dim lErrN As Long, sErrSrc As String, sErrDesc As String, lErrLine As Long
    lErrN = Err.Number: sErrSrc = Err.Source: sErrDesc = Err.Description: lErrLine = Erl
    On Error Resume Next
    If bOwnsProgress Then ThisWorkbook.Maps.ProgressClose
    On Error GoTo 0
    fmodErrors_RaiseError lErrN, sErrSrc, "mxSectorShapes.CreateAllSectorShapes", sErrDesc, lErrLine

End Sub

'------------------------------------------------
'-- Purpose       : Initializes sector shape main physical features
'-- Prerequisites : existing shape
'-- Invoked       : Me>CreateAllSectorShapes
'-- Args          : shape to format
'------------------------------------------------
Private Sub InitSectorShapeFormatting(ByRef oShape As Shape)

On Error GoTo ErrH:

    With oShape.Fill
        .Visible = msoTrue
        .ForeColor.RGB = vbWhite
    End With
    With oShape.Line
        .Visible = msoTrue
        .Weight = 0.025
        .ForeColor.RGB = clSCTLINECOLOR
    End With

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxSectorShapes.InitSectorShapeFormatting", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Sets the font color of every sector shape at the control's level
'-- Prerequisites : none
'-- Invoked       : mxUfCtrlEventsHFormatting2>FntColr
'-- Args          : oCtrl = the caller control
'----------------------------------------------------------
Public Sub SetSctShapesFontColor(ByRef oCtrl As MSForms.control)

    On Error GoTo ErrH:

Dim mxSctShp As mxSectorShape
Dim lColor   As Long
Dim sLvl     As String

    sLvl = Me.MapIDsHandler.GetLvlFromID(oCtrl.Name)
    lColor = -99
    
    For Each mxSctShp In ciSectorShapes
        If mxSctShp.Level = sLvl Then
        If lColor = -99 Then lColor = ThisWorkbook.Maps.MapsDisplayUtils.PickNewColor(mxSctShp.GetFontColor)
        mxSctShp.SetFontColor lColor
        End If
    Next

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxSectorShapes.SetSctShapesFontColor", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Sets the font size of every sector shape at the control's level
'-- Prerequisites : none
'-- Invoked       : mxUfCtrlEventsHFormatting2>FntSize
'-- Args          : oCtrl = the caller control
'----------------------------------------------------------
Public Sub SetSctShapesFontSize(ByRef oCtrl As MSForms.control)

    On Error GoTo ErrH:

Dim mxSctShp    As mxSectorShape
Dim sLvl      As String
Dim lFontSize   As Long

    sLvl = Me.MapIDsHandler.GetLvlFromID(oCtrl.Name)
    lFontSize = oCtrl.Value
    
    For Each mxSctShp In ciSectorShapes
        With mxSctShp
        If .Level = sLvl Then
            .SetFontSize lFontSize
        End If
        End With
    Next
    
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxSectorShapes.SetSctShapesFontSize", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Sets the font size of the value paragraph of a layer's sector shapes at a level
'-- Prerequisites : oCtrl is a sector-colors control (the Colors page)
'-- Invoked       : mxUfCtrlEventsHFormatting2>FntSize
'-- Args          : oCtrl - the caller control (its name carries the level and the colors token)
'----------------------------------------------------------
Public Sub SetSctShapesValueFontSize(ByRef oCtrl As MSForms.control)

    On Error GoTo ErrH:

Dim mxSctShp    As Variant 'mxSectorShape
Dim sLvl        As String, sShpTokenID As String

    With Me.MapIDsHandler
        sLvl = .GetLvlFromID(oCtrl.Name)
        sShpTokenID = .GetIDSectorShapeTokenFromColorToken(.GetDataShapeTypeTokenID(oCtrl.Name))
    End With
    For Each mxSctShp In Me.ParentMap.MapShapes.ByLevelAndTypeTokenID(sLvl, sShpTokenID)
        mxSctShp.ValueFontSize = oCtrl.Value
    Next

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxSectorShapes.SetSctShapesValueFontSize", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Sets the font color of the value paragraph of a layer's sector shapes at a level -
'                   one color picked for all
'-- Prerequisites : oCtrl is a sector-colors control (the Colors page)
'-- Invoked       : mxUfCtrlEventsHFormatting2>FntColr
'-- Args          : oCtrl - the caller control (its name carries the level and the colors token)
'----------------------------------------------------------
Public Sub SetSctShapesValueFontColor(ByRef oCtrl As MSForms.control)

    On Error GoTo ErrH:

Dim mxSctShp    As Variant 'mxSectorShape
Dim sLvl        As String, sShpTokenID As String
Dim lColor      As Long

    With Me.MapIDsHandler
        sLvl = .GetLvlFromID(oCtrl.Name)
        sShpTokenID = .GetIDSectorShapeTokenFromColorToken(.GetDataShapeTypeTokenID(oCtrl.Name))
    End With
    lColor = -99
    For Each mxSctShp In Me.ParentMap.MapShapes.ByLevelAndTypeTokenID(sLvl, sShpTokenID)
        If lColor = -99 Then lColor = ThisWorkbook.Maps.MapsDisplayUtils.PickNewColor(mxSctShp.ValueFontColor)
        mxSctShp.ValueFontColor = lColor
    Next

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxSectorShapes.SetSctShapesValueFontColor", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Sets the line color and transparency of every sector shape at the control's level
'-- Prerequisites : none
'-- Invoked       : mxUfCtrlEventsHFormatting2>LineCol
'-- Args          : oCtrl = the caller control
'-- Returns       : False when the dialog was cancelled
'-- N.B           : the transparency lives in the shape, which the workbook saves : no attributes table column
'----------------------------------------------------------
Public Function SetSctShapesLineColor(ByRef oCtrl As MSForms.control) As Boolean

    On Error GoTo ErrH:

Dim mxSctShp         As mxSectorShape
Dim lColor           As Long
Dim sglTransparency  As Single
Dim sLvl           As String

    sLvl = Me.MapIDsHandler.GetLvlFromID(oCtrl.Name)
    lColor = -99

    For Each mxSctShp In ciSectorShapes
        If sLvl = mxSctShp.Level Then
            If lColor = -99 Then
                If Not ThisWorkbook.Maps.MapsDisplayUtils.PickColorAndTransparency( _
                    Me.ParentMap, mxSctShp.BuiltInShapeObj, Nothing, peFCT_CLRPCK_OBJTYPE_LINE, lColor, sglTransparency) Then Exit Function
            End If
            mxSctShp.SetLineColor lColor
            mxSctShp.BuiltInShapeObj.Line.Transparency = sglTransparency
        End If
    Next
    SetSctShapesLineColor = lColor <> -99

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxSectorShapes.SetSctShapesLineColor", Err.Description, Erl

End Function



'----------------------------------------------------------
' Events (Class)
'----------------------------------------------------------

Private Sub Class_Initialize()
    Set ciSectorShapes = New Collection
End Sub
