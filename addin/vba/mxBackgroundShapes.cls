VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "mxBackgroundShapes"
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
' Class name    : mxBackgroundShapes
' Hierarchy     : ThisWorkbook > mxMaps > mxMap > mxBackgroundShapes
' Purpose       : Collection of the map's mxBackgroundShape objects - the ocean, the frame, the
'                 source's lakes, rivers and lands, the neighbours of a partial drawing and the
'                 credits box - and their drawing. The backdrop is composed here from the draw-time
'                 choice, which the map keeps (mxMap.BackgroundChoice ; see 'conception' 1.09)
' Depends on    : mxBackgroundShape, mxMap, mxMapShapes, mxMapShapesDrawer, mxMapFormatter, mxMapSourceSheet,
'                 mxSectorShapes, mxMapIDsHandler, mxMapsSvgImport,
'                 mxMapsLocalizer, mxMapsLicence, gpcDictionary, fmodArraysFunctions
'
'------------------------------------------------------------------------------


'--------------------------------------
' Properties
'--------------------------------------
' Count                                 Long                                Read-Only   : background shapes count
' Item                                  mxBackgroundShape                   Read-Only   : by index or InstanceUID (default member)
' NewEnum                               IUnknown                            Read-Only   : enumerator for For Each (hidden member)
' Parent                                mxMap                               Read-Write  : write-once, reset by Nothing ; parent map
' ParentMap                             mxMap                               Read-Write  : also wires MapIDsHandler
' MapIDsHandler                         mxMapIDsHandler                     Read-Only   : set through ParentMap
' BackFrameShape                        Shape                               Read-Write  : the frame, or else the ocean ; Nothing when the map has neither
'--------------------------------------

'--------------------------------------
' Methods
'--------------------------------------
' Public  AddBgShape                    (ByRef oShape As Shape) As mxBackgroundShape    : wraps one shape into a new mxBackgroundShape
' Private Remove                        (ByVal vIndexOrInstanceUID As Variant)          : removes one shape from the collection
' Private ReleaseBackgroundShape        (ByVal mxBgdShp As mxBackgroundShape)           : breaks one background shape's reference cycles
' Public  Clear                         ()                                              : empties the collection
' Public  Delete                        (ByRef mxBgdShp As mxBackgroundShape)           : removes the object and deletes its drawn shape
' Public  Load                          ()                                              : rebuilds the collection from the map sheet at load, BackFrameShape included
'
' Public  DrawCreditsBox                ()                                              : draws the credits box, bottom right - idempotent, called at every render
'
' Public  DrawBackdrop                  (ByVal eChoice As peOBJ_MTYPES_BGSMODES, _
'                                        ByVal bInlandWaters As Boolean, _
'                                        ByVal bLand As Boolean, _
'                                        ByVal avNeighbourIDs As Variant)               : draws the neighbours, then the backdrop the draw-time choice asks for
' Private DrawNeighbourShapes           (ByVal avNeighbourIDs As Variant)               : draws the neighbour sectors of a partial drawing as inert land background shapes
' Private DrawBackFrame                 (ByVal eMode As peOBJ_MTYPES_BGSMODES)          : draws the synthetic ocean and / or frame, on the limb or the drawn box
' Private DrawBackgroundComponent       (ByVal eBgdType As peOBJ_MTYPES_BGSTYPES, _
'                                        ByVal dblBaseLeft As Double, _
'                                        ByVal dblBaseTop As Double, _
'                                        ByVal dblBaseWidth As Double, _
'                                        ByVal dblBaseHeight As Double)                 : draws one synthetic component, ocean or frame
' Private IsBgdTypeWanted               (ByVal eBgdType As peOBJ_MTYPES_BGSTYPES, _
'                                        ByVal bInlandWaters As Boolean, _
'                                        ByVal bLand As Boolean, _
'                                        ByVal bBackdrop As Boolean) As Boolean         : whether a background family is drawn - one rule for counting and drawing
' Private DrawFromMapSource             (Optional ByVal bBackdrop As Boolean = True, _
'                                        Optional ByVal bInlandWaters As Boolean = True, _
'                                        Optional ByVal bLand As Boolean = True)        : draws the source's background shapes, by family
' Private ComposeCreditsText            (ByVal bOneLine As Boolean) As String           : the credits text, in the map language : regime part, then data credit
'--------------------------------------

'--------------------------------------
' Events (Class)
'--------------------------------------
' Private Class_Initialize              ()                                              : creates the collection
'--------------------------------------

Option Explicit

'- Class instance variable
Private ciBackgroundShapes              As Collection

'- Class properties variables
Private cpParent                        As mxMap
Private cpParentMap                     As mxMap
Private cpMapIDsHandler                 As mxMapIDsHandler
Private cpBackFrameShape                As Shape

'---- Class constants
Private Const cdblFRAMEMARGIN           As Double = 15    'margin of the synthetic frame, in points
Private Const ciSYNTHETICSERIAL         As Integer = 9    'ID serial of the frame, ocean and credits box drawn here : one digit, above the sources' own codes (01 to 05)


'----------------------------------------------------------
' Properties
'----------------------------------------------------------

Public Property Get Count() As Long
    Count = ciBackgroundShapes.Count
End Property

Public Property Get NewEnum() As IUnknown
Attribute NewEnum.VB_UserMemId = -4
   Set NewEnum = ciBackgroundShapes.[_NewEnum]
End Property

Public Property Get Item(ByVal vIndexOrInstanceUID As Variant) As mxBackgroundShape
   Set Item = ciBackgroundShapes.Item(vIndexOrInstanceUID)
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
' BackFrameShape
''''''''''''''
Public Property Set BackFrameShape(ByVal oBackFrameShape As Shape)
    Set cpBackFrameShape = oBackFrameShape
End Property

Public Property Get BackFrameShape() As Shape
    Set BackFrameShape = cpBackFrameShape
End Property


'----------------------------------------------------------
' Methods
'----------------------------------------------------------

'------------------------------------------------
'-- Purpose       : adds shape passed in argument to mxBackgroundShapes collection
'-- Prerequisites : mxMapIDsHandler
'-- Invoked       : Me>DrawBackgroundComponent, >DrawFromMapSource, >DrawNeighbourShapes, >Load
'-- Args          : any background shape
'------------------------------------------------
Public Function AddBgShape(ByRef oShape As Shape) As mxBackgroundShape
   
    On Error GoTo ErrH:
   
Dim mxBgdShp    As mxBackgroundShape
       
    Set mxBgdShp = New mxBackgroundShape

'---- Sets BackgroundShape main properties
    With mxBgdShp
       
    '-- Inherited properties (except .LayerID instanciated in DrawBackFrame or DrawFromMapSource or Load) plus .Parent
        Set .BuiltInShapeObj = oShape
        .Placement = xlFreeFloating
        '.Visible is true at drawing and stored in built-in object at loading
        .InstanceUID = .BuiltInShapeObj.Name
        .ShapeUID = .InstanceUID
        '.LayerID
        .Level = cpMapIDsHandler.GetLvlFromID(.ShapeUID)
        Set .Parent = Me
        Set .ParentMap = Me.ParentMap
    
    '-- Own properties (except .BdgType instanciated in DrawBackFrame or DrawFromMapSource or Load) less .Parent
        'Dimensions : read, never written back - see mxBackgroundShape>CaptureGeometry
        .CaptureGeometry
        '.BdgType
        .BgdType = cpMapIDsHandler.GetBckgdTypeFromID(.ShapeUID)

    '-- MapShapeText properties
        With .MapShapeText
            '.Parent, .ParentMap
            Set .Parent = mxBgdShp
            Set .ParentMap = Me.ParentMap
            '.TextBuiltInParent
            .InitTextBuiltInParent
            '.Text, .FontSize, .FontColor, .DigitsCount, .IsNumberFormatInPercent
            If Me.ParentMap.LoadingInProgress Then .ReloadTextAndFormatting Else .InitTextAndFormatting
        End With

    End With
    
    ciBackgroundShapes.Add mxBgdShp, mxBgdShp.InstanceUID
    
    Set AddBgShape = mxBgdShp
    
    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxBackgroundShapes.AddBgShape", Err.Description, Erl

End Function

'------------------------------------------------
'-- Purpose       : removes item from collection
'-- Prerequisites : none
'-- Invoked       : Me>Delete
'-- Args          : item index or name
'------------------------------------------------
Private Sub Remove(ByVal vIndexOrInstanceUID As Variant)
    
    On Error GoTo ErrH:
    
    ReleaseBackgroundShape Item(vIndexOrInstanceUID)
    ciBackgroundShapes.Remove vIndexOrInstanceUID

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxBackgroundShapes.Remove", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Breaks every reference cycle held by one background shape
'-- Prerequisites : none - a Nothing argument is a no-op
'-- Invoked       : Me>Clear, >Remove
'-- Args          : mxBgdShp - the background shape to release
'-- N.B           : the shape and its text hold each other, and the shape holds ParentMap :
'                   one orphan pins the whole map graph
'----------------------------------------------------------
Private Sub ReleaseBackgroundShape(ByVal mxBgdShp As mxBackgroundShape)

    On Error GoTo ErrH:

    If mxBgdShp Is Nothing Then Exit Sub

    If Not mxBgdShp.MapShapeText Is Nothing Then
        Set mxBgdShp.MapShapeText.Parent = Nothing      'shape <-> text cycle
        Set mxBgdShp.MapShapeText.ParentMap = Nothing
    End If
    Set mxBgdShp.Parent = Nothing
    Set mxBgdShp.ParentMap = Nothing

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxBackgroundShapes.ReleaseBackgroundShape", Err.Description, Erl

End Sub

'------------------------------------------------
'-- Purpose       : clears collection
'-- Prerequisites : none
'-- Invoked       : mxMap>ReleaseMap
'------------------------------------------------
Public Sub Clear()
 
    On Error GoTo ErrH:
 
Dim mxBgdShp As mxBackgroundShape
    
    For Each mxBgdShp In ciBackgroundShapes
        ReleaseBackgroundShape mxBgdShp
    Next
    Set ciBackgroundShapes = New Collection 'Deletes descending bounds
    
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxBackgroundShapes.Clear", Err.Description, Erl
    
End Sub

'------------------------------------------------
'-- Purpose       : removes mxbackgroundshape object from collection and deletes linked shape from sheet
'-- Prerequisites : none
'-- Invoked       : /
'-- Args          : mxbackgroundshape object to delete
'------------------------------------------------
Public Sub Delete(ByRef mxBgdShp As mxBackgroundShape)

    On Error GoTo ErrH:

    Me.ParentMap.MapFormatter.DeleteShape mxBgdShp.ShapeUID
    Remove mxBgdShp.ShapeUID
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxBackgroundShapes.Delete", Err.Description, Erl

End Sub

'------------------------------------------------
'-- Purpose       : loads collection on Map initialization
'-- Prerequisites : none
'-- Invoked       : mxMaps>LoadMap
'------------------------------------------------
Public Sub Load()

    On Error GoTo ErrH:

Dim oShp          As Shape
Dim mxBgdShp      As mxBackgroundShape
Dim sBckShpName   As String
Dim sOceanShpName As String

    For Each oShp In Me.Parent.MapSheet.Shapes
        
        If cpMapIDsHandler.IsShapeABackgroundShape(oShp.Name) Then
            
'---- Adds shape to BackgroundShapes collection and instantiates mxBackgroundShape properties inherited from mxMapShape except .LayerID plus .parent property
            Set mxBgdShp = Me.AddBgShape(oShp)
 
'---- Instantiates mxBackgroundShape properties not instantiated in AddBgShape : .LayerID, .BdgType
            With mxBgdShp
            '.LayerID
            .LayerID = cpMapIDsHandler.GetIDLayerID(.ShapeUID)
            '.BdgType
            .BgdType = cpMapIDsHandler.GetBckgdTypeFromID(.ShapeUID)
            'instantiates backframe name according to type
            If .BgdType = peOBJ_MTYPES_BGSTYPE_FRAME Then
                sBckShpName = oShp.Name
            ElseIf .BgdType = peOBJ_MTYPES_BGSTYPE_OCEAN Then
                sOceanShpName = oShp.Name
            End If
            End With
        
        End If
    
    Next

'---- Sets BackFrameShape
    
    With Me.Parent.MapSheet.Shapes
    
    If sBckShpName <> "" Then
       Set Me.BackFrameShape = .Item(sBckShpName)
    ElseIf sOceanShpName <> "" Then
       Set Me.BackFrameShape = .Item(sOceanShpName)
    End If
    If sOceanShpName <> "" Then Me.ParentMap.MapFormatter.SendToBack sOceanShpName
    If sBckShpName <> "" Then Me.ParentMap.MapFormatter.SendToBack sBckShpName
    
    End With

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxBackgroundShapes.Load", Err.Description, Erl

End Sub

'------------------------------------------------
'-- Purpose       : Draws the credits box : the data attribution our sources' licences require,
'                   plus the product line the licence regime decides. Bottom right of the map
'-- Prerequisites : the map is drawn ; ParentMap>GetDrawnBounds can answer
'-- Invoked       : mxMapLayout>SetPrintArea (drawing, paper format, legend position) ;
'                   mxMap>RelabelMap
'-- N.B           : idempotent : it drops the previous box first, so it can be called at every render, and
'                   an altered box does not survive the next one
'-- N.B           : it suspends the watch itself, unlike the other Draw* of this class, which run inside
'                   the suspended window of DrawMap : this one runs after ScaleMap, which resumes the
'                   watch. Built before ScaleMap, the box would come out clipped
'-- N.B           : one line when the map is wide enough, else two lines, then a smaller font, never below
'                   csngFONTFLOOR. A box still too wide at the floor overflows rather than lose part of an
'                   attribution
'------------------------------------------------
Public Sub DrawCreditsBox()

    On Error GoTo ErrH:

Dim mxBgdShp     As mxBackgroundShape, mxOldShp    As mxBackgroundShape
Dim oBox         As Shape
Dim sText        As String
Dim dblTop       As Double, dblLeft As Double
Dim dblBottom    As Double, dblRight As Double
Dim dblAvailable As Double
Dim sngSize      As Single
Const cdblMARGIN    As Double = 4       'half a line : the box breathes without leaving the frame
Const csngFONTSIZE  As Single = 8
Const csngFONTFLOOR As Single = 6       'below it, printed text stops being readable

    Me.Parent.MapShapes.MapShapesEventsWatch.SuspendWatching

'---- the previous box goes first. Collected, then deleted : never delete while walking
    For Each mxBgdShp In Me
        If mxBgdShp.BgdType = peOBJ_MTYPES_BGSTYPE_CREDITS Then
            Set mxOldShp = mxBgdShp
            Exit For
        End If
    Next mxBgdShp
    If Not mxOldShp Is Nothing Then
        '-- the drawn shape may already be gone : deleted by hand with the watcher suspended, or
        '   by a licensee, whose deletion is not refused. Delete would then raise on a dead
        '   shape - only the model object is dropped in that case
        Dim oStillThere As Shape
        On Error Resume Next
        Set oStillThere = Me.ParentMap.MapSheet.Shapes(mxOldShp.ShapeUID)
        On Error GoTo ErrH:
        If oStillThere Is Nothing Then Remove mxOldShp.ShapeUID Else Me.Delete mxOldShp
    End If
    sText = ComposeCreditsText(True)
    If Len(sText) = 0 Then GoTo ExitSub 'a source crediting nothing : nothing to draw

    Me.ParentMap.GetDrawnBounds dblTop, dblLeft, dblBottom, dblRight

'---- drawn oversized, then shrunk onto its own text : the width depends on the language and
'     on the source's credit, and no caller can know it in advance
    Set oBox = Me.ParentMap.MapShapesDrawer.DrawMapShape( _
                   peOBJ_DRAWER_SHPTYPE_TEXTBOX, msoTextOrientationHorizontal, _
                   dblLeft, dblTop, 400, 14)
    With oBox
        .Line.Visible = msoFalse
        .Fill.Visible = msoFalse
        With .TextFrame2
            .WordWrap = msoFalse
            .MarginLeft = 0
            .MarginRight = 0
            .MarginTop = 0
            .MarginBottom = 0
            .TextRange.Text = sText
            .TextRange.Font.Size = csngFONTSIZE
            .TextRange.Font.Fill.ForeColor.RGB = RGB(89, 89, 89)    'N.B:constant, neutral grey
            .TextRange.ParagraphFormat.Alignment = msoAlignRight    'both lines end at the frame
            .AutoSize = msoAutoSizeShapeToFitText
        End With
        '-- clipped, a line that overflows the box by a hair is not drawn at all, attribution included
        .TextFrame.HorizontalOverflow = xlOartHorizontalOverflowOverflow
        .TextFrame.VerticalOverflow = xlOartVerticalOverflowOverflow
    End With

'---- one line too wide for the map : the data attribution goes to a second line
    dblAvailable = dblRight - dblLeft - 2 * cdblMARGIN
    If dblAvailable > 0 And oBox.Width > dblAvailable Then
        oBox.TextFrame2.TextRange.Text = ComposeCreditsText(False)
        oBox.TextFrame2.AutoSize = msoAutoSizeShapeToFitText
    End If

'---- the font follows the drawn width : a first guess in proportion, then half points down
'     until the box fits or the floor is reached
    If dblAvailable > 0 And oBox.Width > dblAvailable Then
        sngSize = Int(csngFONTSIZE * dblAvailable / oBox.Width * 2) / 2
        If sngSize < csngFONTFLOOR Then sngSize = csngFONTFLOOR
        Do
            oBox.TextFrame2.TextRange.Font.Size = sngSize
            oBox.TextFrame2.AutoSize = msoAutoSizeShapeToFitText
            If oBox.Width <= dblAvailable Or sngSize <= csngFONTFLOOR Then Exit Do
            sngSize = sngSize - 0.5
        Loop
    End If

'---- Sets creditbox position : bottom right of the drawn map, inside its bounds
    oBox.Left = dblRight - oBox.Width - cdblMARGIN
    oBox.top = dblBottom - oBox.Height - cdblMARGIN

'---- Sets creditbox shape name
    oBox.Name = cpMapIDsHandler.MakeBgdShapeID(peOBJ_MTYPES_BGSTYPE_CREDITS, ciSYNTHETICSERIAL)

'---- Adds creditbox shape to collection as mxBackgroundshape
    Set mxBgdShp = Me.AddBgShape(oBox)
    With mxBgdShp
        .LayerID = cpMapIDsHandler.GetIDDefaultLayerIDFromDTypeTokenID( _
                       peOBJ_MTYPES_BGSTYPE_CREDITS & cpMapIDsHandler.SetSuffixBackgroundShapeSuffix, _
                       peOBJ_MTYPES_BGSTYPE_CREDITS)
        .BgdType = peOBJ_MTYPES_BGSTYPE_CREDITS
    End With

    Me.Parent.MapShapes.Update

ExitSub:
    Me.Parent.MapShapes.MapShapesEventsWatch.ResumeWatching
    Exit Sub

ErrH:
    '-- capture first : ResumeWatching below must not be what Err reports
    Dim lErrN As Long, sErrSrc As String, sErrDesc As String, lErrLine As Long
    lErrN = Err.Number: sErrSrc = Err.Source: sErrDesc = Err.Description: lErrLine = Erl
    On Error Resume Next
    Me.Parent.MapShapes.MapShapesEventsWatch.ResumeWatching
    On Error GoTo 0
    fmodErrors_RaiseError lErrN, sErrSrc, "mxBackgroundShapes.DrawCreditsBox", sErrDesc, lErrLine

End Sub

'------------------------------------------------
'-- Purpose       : Draws the map's background as the draw-time choice asks : the neighbours of a
'                   partial drawing first, then the source's own ocean, a synthetic ocean or frame,
'                   or none - plus the source's inland waters and lands, each on its own flag, over
'                   any backdrop
'-- Prerequisites : the sector shapes are drawn : DrawBackFrame measures them, neighbours included
'-- Invoked       : mxMap>DrawMap
'-- Args          : eChoice        - the draw-time choice (mxMap.BackgroundChoice)
'                   bInlandWaters  - draw the source's lakes and rivers (mxMap.AreInlandWatersDrawn)
'                   bLand          - draw the source's land lines (mxMap.AreSourceLandsDrawn)
'                   avNeighbourIDs - the greyed neighbours (mxMapSourceSheet.SelectedNeighbourIDs) ;
'                                    Empty when none
'-- N.B           : the choices stay on the map, which persists them in the project block of the
'                   backup ; this collection only composes its drawing from them. A choice that is
'                   not a mode raises
'-- N.B           : the neighbours go first : their SendToBack, then the backdrop's own one, stack
'                   frame / ocean / neighbours / sectors bottom-up
'------------------------------------------------
Public Sub DrawBackdrop(ByVal eChoice As peOBJ_MTYPES_BGSMODES, _
                        ByVal bInlandWaters As Boolean, _
                        ByVal bLand As Boolean, _
                        ByVal avNeighbourIDs As Variant)

    On Error GoTo ErrH:

    DrawNeighbourShapes avNeighbourIDs

    Select Case eChoice
        Case peOBJ_MTYPES_BGSMODE_SRCOCEAN
            DrawFromMapSource bInlandWaters:=bInlandWaters, bLand:=bLand
        Case peOBJ_MTYPES_BGSMODE_SRCOCEANFRAME
            DrawFromMapSource bInlandWaters:=bInlandWaters, bLand:=bLand
            DrawBackFrame peOBJ_MTYPES_BGSMODE_FRAME
        Case peOBJ_MTYPES_BGSMODE_OCEAN, peOBJ_MTYPES_BGSMODE_FRAME, peOBJ_MTYPES_BGSMODE_OCEANFRAME
            '-- the source's own lines, without its water : inland waters and lands may top any
            '   backdrop, a synthetic one included
            If bInlandWaters Or bLand Then _
                DrawFromMapSource bBackdrop:=False, bInlandWaters:=bInlandWaters, bLand:=bLand
            DrawBackFrame eChoice
        Case peOBJ_MTYPES_BGSMODE_NONE
            If bInlandWaters Or bLand Then _
                DrawFromMapSource bBackdrop:=False, bInlandWaters:=bInlandWaters, bLand:=bLand
        Case Else
            Err.Raise peERR_ERRHDL_CODENBR_UNEXPECTEDACTION, "mxBackgroundShapes.DrawBackdrop", _
                "Background choice " & eChoice & " is not a background mode."
    End Select

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxBackgroundShapes.DrawBackdrop", Err.Description, Erl

End Sub

'------------------------------------------------
'-- Purpose       : draws the neighbor sectors of a partial drawing as inert land
'                   background shapes - grey context behind the selected sectors
'-- Prerequisites : MapShapesDrawer ; the source resolves
'-- Invoked       : mxMap>DrawBackdrop
'-- Args          : avNeighbourIDs - 2D array of GroupedID / absolute level pairs, built
'                   by ufMapChoice>GetSelectedIDsArray ; Empty when no neighbour is greyed
'------------------------------------------------
Private Sub DrawNeighbourShapes(ByVal avNeighbourIDs As Variant)

    On Error GoTo ErrH:

Dim oShape       As Shape
Dim mxBgdShp     As mxBackgroundShape
Dim avShapes()
Dim sParentedID  As String
Dim sLayerID     As String
Dim i            As Long, j As Long
Const iGROUPEDID As Integer = 1
Const iLEVEL     As Integer = 2

    #If mxDEBUG Then
    Dim dblStep As Double
    #End If

    If fmodArraysFunctions.IsArrayEmpty(avNeighbourIDs) Then Exit Sub

    For i = LBound(avNeighbourIDs, 1) To UBound(avNeighbourIDs, 1)

        sParentedID = cpMapIDsHandler.GetIDParentedIDFromGroupedID( _
                      CStr(avNeighbourIDs(i, iGROUPEDID)), CInt(avNeighbourIDs(i, iLEVEL)))

        #If mxDEBUG Then
        dblStep = xdevNow
        #End If
        avShapes = Me.Parent.MapShapesDrawer.DrawFreeForm(sParentedID, bDropArtefacts:=True)
        #If mxDEBUG Then
        pdblBgDraw = pdblBgDraw + xdevNow - dblStep
        #End If

        For j = LBound(avShapes, 1) To UBound(avShapes, 1)
            sLayerID = cpMapIDsHandler.GetIDDefaultLayerIDFromDTypeTokenID( _
                           peOBJ_MTYPES_BGSTYPE_LAND & cpMapIDsHandler.SetSuffixBackgroundShapeSuffix, _
                           peOBJ_MTYPES_BGSTYPE_LAND)
            Set oShape = avShapes(j, 1)
            oShape.Name = cpMapIDsHandler.MakeBgdShapeID(peOBJ_MTYPES_BGSTYPE_LAND, sParentedID, j)
            #If mxDEBUG Then
            dblStep = xdevNow
            #End If
            Set mxBgdShp = Me.AddBgShape(oShape)
            #If mxDEBUG Then
            pdblBgAdd = pdblBgAdd + xdevNow - dblStep
            plBgShapes = plBgShapes + 1
            dblStep = xdevNow
            #End If
            With mxBgdShp
                .LayerID = sLayerID
                .BgdType = peOBJ_MTYPES_BGSTYPE_LAND
                With .BuiltInShapeObj
                    '-- LAND face : twin of the LAND case in DrawFromMapSource
                    .Fill.ForeColor.RGB = RGB(217, 217, 217) 'N.B:constant
                    .Line.ForeColor.RGB = RGB(166, 166, 166) 'N.B:constant
                    .Line.Weight = 0.025
                    #If mxDEBUG Then
                    pdblBgFmt = pdblBgFmt + xdevNow - dblStep
                    dblStep = xdevNow
                    #End If
                    Me.ParentMap.MapFormatter.SendToBack .Name
                    #If mxDEBUG Then
                    pdblBgZOrder = pdblBgZOrder + xdevNow - dblStep
                    #End If
                End With
            End With

        Next j

    Next i

'---- Adds shapes to MapShapes collection
    Me.Parent.MapShapes.Update

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxBackgroundShapes.DrawNeighbourShapes", Err.Description, Erl

End Sub

'------------------------------------------------
'-- Purpose       : Draws the map's background : measures the box that surrounds the drawn land,
'                   then puts on it the ocean disc and / or the frame the mode asks for
'-- Prerequisites : MapShapes, SectorShapes, MapIDsHandler ; the sector and background shapes are
'                   already drawn, since the box is measured on them
'-- Invoked       : Me>DrawBackdrop
'-- Args          : eMode - the background mode to draw ; none draws nothing
'-- N.B           : timed under mxDEBUG, by four accumulators : the ShapeUID array, the Shapes.Range
'                   resolution by name (quadratic, ten times slower than by index), the bounding-box loop
'                   with its COM geometry reads, and MapShapes.Update
'------------------------------------------------
Private Sub DrawBackFrame(ByVal eMode As peOBJ_MTYPES_BGSMODES)

    On Error GoTo ErrH:
    
    #If mxDEBUG Then
    Dim dblFrameStep As Double, dblSubStep As Double, dblSubStep2 As Double
    dblFrameStep = xdevNow
    #End If

Dim oShp        As Shape
Dim oBoxRange   As ShapeRange
Dim mxSctShp    As mxSectorShape
Dim asShapes()  As String
Dim dblLeft     As Double, dblRight As Double
Dim dblBottom   As Double, dblTop As Double, dblWidth As Double, dblHeight As Double, dblMargin As Double
Dim n           As Long
Dim bFirst      As Boolean

    If eMode = peOBJ_MTYPES_BGSMODE_NONE Then Exit Sub

'---- Base box = the SectorShapes' bbox. Curved outlines (an ellipse) are transposed onto the
'     projection's extent through the ocean ratios measured at import (mapshaper limb vs land)
    #If mxDEBUG Then
    dblSubStep = xdevNow
    #End If

    For Each mxSctShp In Me.Parent.SectorShapes
        ReDim Preserve asShapes(0 To n)
        asShapes(n) = mxSctShp.ShapeUID
        n = n + 1
    Next

    '-- The neighbour shapes (inert LAND context, drawn just before this) belong to the drawn extent : without
    '   them the background would cover the selection alone and the neighbours would overflow it
    Dim mxBgdNghb As mxBackgroundShape
    For Each mxBgdNghb In Me
        If mxBgdNghb.BgdType = peOBJ_MTYPES_BGSTYPE_LAND Then
            ReDim Preserve asShapes(0 To n)
            asShapes(n) = mxBgdNghb.ShapeUID
            n = n + 1
        End If
    Next

    #If mxDEBUG Then
    pdblBFKeys = pdblBFKeys + xdevNow - dblSubStep
    plBFKeys = plBFKeys + n
    dblSubStep = xdevNow
    #End If

    ThisWorkbook.Maps.ProgressLocal 0.82
    Set oBoxRange = ActiveSheet.Shapes.Range(asShapes)

    #If mxDEBUG Then
    pdblBFResolve = pdblBFResolve + xdevNow - dblSubStep
    dblSubStep = xdevNow
    #End If

    bFirst = True
    For Each oShp In oBoxRange
        If bFirst Then
            dblLeft = oShp.Left: dblTop = oShp.top
            dblRight = oShp.Left + oShp.Width: dblBottom = oShp.top + oShp.Height
            bFirst = False
        Else
            If oShp.Left < dblLeft Then dblLeft = oShp.Left
            If oShp.top < dblTop Then dblTop = oShp.top
            If oShp.Left + oShp.Width > dblRight Then dblRight = oShp.Left + oShp.Width
            If oShp.top + oShp.Height > dblBottom Then dblBottom = oShp.top + oShp.Height
        End If
    Next

    #If mxDEBUG Then
    pdblBFBox = pdblBFBox + xdevNow - dblSubStep
    dblSubStep = xdevNow
    #End If

    dblWidth = dblRight - dblLeft
    dblHeight = dblBottom - dblTop

'---- Limb : when the source measured one at import, the background sits on the projection's limb instead
'     of on the drawn land. The sheet box and mx-drawn-extent describe the same object, so the limb's
'     overhang is a pure fraction of that box. Optional : a source without the annotation keeps the land's
'     box
    Dim dblLx1 As Double, dblLy1 As Double, dblLx2 As Double, dblLy2 As Double
    Dim dblPx1 As Double, dblPy1 As Double, dblPx2 As Double, dblPy2 As Double
    Dim dblSx1 As Double, dblSy1 As Double, dblSx2 As Double, dblSy2 As Double
    Dim dblFx1 As Double, dblFy1 As Double, dblFx2 As Double, dblFy2 As Double
    Dim sSrcInfo As String
    Dim bWholeMap As Boolean, bLimbUsed As Boolean


    Dim dblB0L As Double, dblB0T As Double, dblB0W As Double, dblB0H As Double
    dblB0L = dblLeft: dblB0T = dblTop: dblB0W = dblWidth: dblB0H = dblHeight

    sSrcInfo = Me.Parent.MapSourceSheet.GetSettingsProjectionInfo

    With Me.Parent.Parent.MapsSvgImport
    If .ParseAnnotatedBox(sSrcInfo, "mx-limb-extent:", dblLx1, dblLy1, dblLx2, dblLy2) Then
    If .ParseAnnotatedBox(sSrcInfo, "mx-drawn-extent:", dblPx1, dblPy1, dblPx2, dblPy2) Then

    '-- the limb describes the whole map : on a partial drawing, the ratio would place it around the fragment.
    '   The drawing is complete when the map's frozen SVG box matches the source's drawn one, and assumed
    '   complete when neither is annotated
        bWholeMap = True
        If .ParseAnnotatedBox(Me.Parent.ProjectionInfo, "mx-fragment-svgbox:", _
                              dblFx1, dblFy1, dblFx2, dblFy2) Then
            If .ParseAnnotatedBox(sSrcInfo, "mx-drawn-svgbox:", dblSx1, dblSy1, dblSx2, dblSy2) Then
                bWholeMap = (Abs(dblFx1 - dblSx1) < 0.5 And Abs(dblFy1 - dblSy1) < 0.5 And _
                             Abs(dblFx2 - dblSx2) < 0.5 And Abs(dblFy2 - dblSy2) < 0.5)
            End If
        End If

        If bWholeMap And (dblPx2 - dblPx1) > 0 And (dblPy2 - dblPy1) > 0 Then
        '-- Y is flipped once : the sheet grows downwards, the projection upwards, so the top
        '   overhang is measured on the ymax side
            dblLeft = dblLeft - ((dblPx1 - dblLx1) / (dblPx2 - dblPx1)) * dblWidth
            dblTop = dblTop - ((dblLy2 - dblPy2) / (dblPy2 - dblPy1)) * dblHeight
            dblWidth = dblWidth * (dblLx2 - dblLx1) / (dblPx2 - dblPx1)
            dblHeight = dblHeight * (dblLy2 - dblLy1) / (dblPy2 - dblPy1)
            bLimbUsed = True
        End If

    End If
    End If
    End With

    #If mxDEBUG = 1 Then
    pdblBFLimb = pdblBFLimb + xdevNow - dblSubStep
    dblSubStep = xdevNow
    '-- limb diagnostics
    Debug.Print "LIMB  used=" & bLimbUsed & "  whole=" & bWholeMap & _
                "  mode=" & eMode & "  backframe=" & (Not Me.BackFrameShape Is Nothing)
    Debug.Print "  drawn P  " & Format$(dblPx1, "0") & " " & Format$(dblPy1, "0") & _
                            " " & Format$(dblPx2, "0") & " " & Format$(dblPy2, "0")
    Debug.Print "  limb  L  " & Format$(dblLx1, "0") & " " & Format$(dblLy1, "0") & _
                            " " & Format$(dblLx2, "0") & " " & Format$(dblLy2, "0")
    Debug.Print "  box avant L=" & Format$(dblB0L, "0.0") & " T=" & Format$(dblB0T, "0.0") & _
                            " W=" & Format$(dblB0W, "0.0") & " H=" & Format$(dblB0H, "0.0")
    Debug.Print "  box apres L=" & Format$(dblLeft, "0.0") & " T=" & Format$(dblTop, "0.0") & _
                            " W=" & Format$(dblWidth, "0.0") & " H=" & Format$(dblHeight, "0.0")
    dblSubStep = xdevNow
    #End If

'---- Base box : ocean frame if exists, otherwise SectorShapes bbox
'     Extends base too ocean source if exists
'     Skipped once the limb has spoken : it is the projection's extent, and widening it to an
'     imported ocean rectangle could only make it wrong
    If Not bLimbUsed Then
    If Not Me.BackFrameShape Is Nothing Then
        dblRight = dblLeft + dblWidth: dblBottom = dblTop + dblHeight
        With Me.BackFrameShape
            If .Left < dblLeft Then dblLeft = .Left
            If .top < dblTop Then dblTop = .top
            If .Left + .Width > dblRight Then dblRight = .Left + .Width
            If .top + .Height > dblBottom Then dblBottom = .top + .Height
        End With
        dblWidth = dblRight - dblLeft: dblHeight = dblBottom - dblTop
    End If
    End If

'---- Reserves the margin of what is drawn -> offsets all shapes if necessary
'   ... and also whenever the limb was used : the background box is then wider than the shapes it
'   surrounds and may start at a negative Left or Top, which Excel clamps to the sheet origin.
'   The margin counted is the one Me>DrawBackgroundComponent draws : a frame's ; the ocean takes none
    dblMargin = IIf(eMode = peOBJ_MTYPES_BGSMODE_FRAME Or _
                    eMode = peOBJ_MTYPES_BGSMODE_OCEANFRAME, cdblFRAMEMARGIN, 0)
    If dblMargin > 0 Or bLimbUsed Then
    Dim dblDX As Double, dblDY As Double
        Dim lWasN As Long
        Dim mxBgdShp As mxBackgroundShape
        If dblLeft - dblMargin < 0 Then dblDX = dblMargin - dblLeft
        If dblTop - dblMargin < 0 Then dblDY = dblMargin - dblTop
        If dblDX > 0 Or dblDY > 0 Then
        '-- LAND rows are skipped : the neighbours were already collected with the drawn extent, and a
        '   shape listed twice in the ShapeRange moves twice as far as the sectors
        '   The ShapeRange is re-resolved only when the loop added a name : Shapes.Range by name scans
        '   the whole collection for each name
            lWasN = n
            For Each mxBgdShp In Me
                If mxBgdShp.BgdType <> peOBJ_MTYPES_BGSTYPE_LAND Then
                    ReDim Preserve asShapes(0 To n)
                    asShapes(n) = mxBgdShp.ShapeUID
                    n = n + 1
                End If
            Next

            #If mxDEBUG = 1 Then
            dblSubStep2 = xdevNow
            #End If

            If n > lWasN Then Set oBoxRange = ActiveSheet.Shapes.Range(asShapes)

            #If mxDEBUG = 1 Then
            pdblBFMove2 = pdblBFMove2 + xdevNow - dblSubStep2
            dblSubStep2 = xdevNow
            #End If

            ThisWorkbook.Maps.ProgressLocal 0.9
            With oBoxRange
                .IncrementLeft dblDX
                .IncrementTop dblDY
            End With

            #If mxDEBUG = 1 Then
            pdblBFIncr = pdblBFIncr + xdevNow - dblSubStep2
            #End If
            dblLeft = dblLeft + dblDX: dblTop = dblTop + dblDY
        End If
    End If

    #If mxDEBUG = 1 Then
    pdblBFMove = pdblBFMove + xdevNow - dblSubStep
    dblSubStep = xdevNow
    #End If

Debug.Print "BACKFRAME mode=" & eMode & " top=" & dblTop & " left=" & dblLeft

'---- draws backframe
    If eMode = peOBJ_MTYPES_BGSMODE_OCEAN Or eMode = peOBJ_MTYPES_BGSMODE_OCEANFRAME Then _
        DrawBackgroundComponent peOBJ_MTYPES_BGSTYPE_OCEAN, dblLeft, dblTop, dblWidth, dblHeight
    If eMode = peOBJ_MTYPES_BGSMODE_FRAME Or eMode = peOBJ_MTYPES_BGSMODE_OCEANFRAME Then _
        DrawBackgroundComponent peOBJ_MTYPES_BGSTYPE_FRAME, dblLeft, dblTop, dblWidth, dblHeight

    #If mxDEBUG = 1 Then
    pdblBFComp = pdblBFComp + xdevNow - dblSubStep
    dblSubStep = xdevNow
    #End If

    Me.Parent.MapShapes.Update

    #If mxDEBUG = 1 Then
    pdblBFUpdate = pdblBFUpdate + xdevNow - dblSubStep
    plBFCalls = plBFCalls + 1
    pdblBgFrame = pdblBgFrame + xdevNow - dblFrameStep
    #End If

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxBackgroundShapes.DrawBackFrame", Err.Description, Erl

End Sub

'------------------------------------------------
'-- Purpose       :Draws background component
'-- Invoked       : Me>DrawBackFrame
'------------------------------------------------
Private Sub DrawBackgroundComponent(ByVal eBgdType As peOBJ_MTYPES_BGSTYPES, _
        ByVal dblBaseLeft As Double, ByVal dblBaseTop As Double, _
        ByVal dblBaseWidth As Double, ByVal dblBaseHeight As Double)

    On Error GoTo ErrH:

Dim oShape          As Shape
Dim mxBgdShp        As mxBackgroundShape
Dim dblMargin       As Double
Dim eAutoShape      As MsoAutoShapeType
Dim sLayerID        As String

    '-- FRAME
    If eBgdType = peOBJ_MTYPES_BGSTYPE_FRAME Then
        dblMargin = cdblFRAMEMARGIN
        eAutoShape = msoShapeRectangle
    '-- OCEAN
    Else
        '-- no margin : the ocean sits on the drawn land's box. Where the frame cuts countries
        '   (orthographic Europe), the cut sectors' own outline is the water's edge
        eAutoShape = IIf(Me.Parent.MapSourceSheet.GetSettingsBackFrameGeometry = peOBJ_MTYPES_BGSFRAMEGEOM_ELLIPSE, _
                         msoShapeOval, msoShapeRectangle)
    End If

    sLayerID = cpMapIDsHandler.GetIDDefaultLayerIDFromDTypeTokenID( _
                   eBgdType & cpMapIDsHandler.SetSuffixBackgroundShapeSuffix, eBgdType)

    Set oShape = Me.ParentMap.MapShapesDrawer.DrawMapShape( _
                     peOBJ_DRAWER_SHPTYPE_AUTOSHAPE, eAutoShape, _
                     dblBaseLeft - dblMargin, dblBaseTop - dblMargin, _
                     dblBaseWidth + dblMargin * 2, dblBaseHeight + dblMargin * 2)
    oShape.Name = cpMapIDsHandler.MakeBgdShapeID(eBgdType, ciSYNTHETICSERIAL)

    Set mxBgdShp = Me.AddBgShape(oShape)
    With mxBgdShp
        .LayerID = sLayerID
        .BgdType = eBgdType
        With .BuiltInShapeObj
            Select Case eBgdType
                Case peOBJ_MTYPES_BGSTYPE_FRAME
                    .Fill.Visible = msoFalse
                    .Line.Visible = msoTrue
                    Set Me.BackFrameShape = mxBgdShp.BuiltInShapeObj    'the frame first, as in Me>Load
                Case peOBJ_MTYPES_BGSTYPE_OCEAN
                    .Fill.ForeColor.RGB = RGB(179, 208, 235) 'ocean blue
                    .Line.Visible = msoFalse
                    If Me.BackFrameShape Is Nothing Then Set Me.BackFrameShape = mxBgdShp.BuiltInShapeObj
            End Select
        End With
    End With
    Me.ParentMap.MapFormatter.SendToBack oShape.Name

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxBackgroundShapes.DrawBackgroundComponent", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Whether a background family is wanted in this drawing. The rule, in one place :
'                   the counting pass and the drawing loop must agree, or the progress bar lies
'-- Prerequisites : none
'-- Invoked       : Me>DrawFromMapSource (twice : counting pass, then drawing loop)
'-- Args          : eBgdType       - the row's background family
'                   bInlandWaters  - lakes and rivers asked for
'                   bLand          - the source's own land asked for
'                   bBackdrop      - anything else (ocean, backdrop) asked for
'-- Returns       : True when that row must be drawn
'----------------------------------------------------------
Private Function IsBgdTypeWanted(ByVal eBgdType As peOBJ_MTYPES_BGSTYPES, _
                                 ByVal bInlandWaters As Boolean, _
                                 ByVal bLand As Boolean, _
                                 ByVal bBackdrop As Boolean) As Boolean

    Select Case eBgdType
        Case peOBJ_MTYPES_BGSTYPE_LAKE, peOBJ_MTYPES_BGSTYPE_RIVER
            IsBgdTypeWanted = bInlandWaters
        Case peOBJ_MTYPES_BGSTYPE_LAND
            IsBgdTypeWanted = bLand
        Case Else
            IsBgdTypeWanted = bBackdrop
    End Select

End Function

'------------------------------------------------
'-- Purpose       : draws background shapes from map source sheet
'-- Prerequisites : MapShapes, MapSourceSheet, MapIDsHandler
'-- Invoked       : Me>DrawBackdrop
'-- Args          : bBackdrop     - draw the source's OCEAN and FRAME lines
'                   bInlandWaters - draw the source's LAKE and RIVER lines
'                   bLand         - draw the source's LAND lines (neighbouring decor)
'-- N.B           : three independent families, because the three choices are independent in
'                   the form : a source may carry lands and no ocean at all
'------------------------------------------------
Private Sub DrawFromMapSource( _
    Optional ByVal bBackdrop As Boolean = True, _
    Optional ByVal bInlandWaters As Boolean = True, _
    Optional ByVal bLand As Boolean = True)
                             
    On Error GoTo ErrH:

Dim oShape          As Shape
Dim mxBgdShp        As mxBackgroundShape
Dim avMapSource()
Dim avShapes()
Dim sLayerID        As String
Dim eBgdType        As peOBJ_MTYPES_BGSTYPES
Dim i               As Long, j As Long
Dim iBgdType        As Integer, iBdgShpParentedID As Integer
Dim dctDone         As gpcDictionary

#If mxDEBUG Then
Dim dblStep As Double
#End If

    avMapSource = Me.Parent.MapSourceSheet.GetMapDataParentedIDToBgdTypeArray

'---- Draws background shapes
    Set dctDone = New gpcDictionary

'---- Progress : the unit is a row that draws, never a row scanned - avMapSource holds the whole
'     source, sectors included, and only one background row per ParentedID draws. The counting
'     pass scans the array in memory with the same filter as the drawing loop (IsBgdTypeWanted)
    Dim lDrawTotal As Long, lDrawDone As Long, lShapeDone As Long
    Dim sProgressText As String
    Dim dctCount As gpcDictionary

    sProgressText = ThisWorkbook.Maps.MapsLocalizer.GetText("UFM_UFPRGSBR_MSG_TEXT_DRAWINGBACKGROUNDS") & " "
    iBdgShpParentedID = LBound(avMapSource, 2): iBgdType = UBound(avMapSource, 2)
    Set dctCount = New gpcDictionary
    For i = UBound(avMapSource, 1) To LBound(avMapSource, 1) + 1 Step -1
        If avMapSource(i, iBgdType) <> vbNullString _
           And Not dctCount.Exists(avMapSource(i, iBdgShpParentedID)) Then
            dctCount.Add avMapSource(i, iBdgShpParentedID), True
            If IsBgdTypeWanted(avMapSource(i, iBgdType), bInlandWaters, bLand, bBackdrop) Then _
                lDrawTotal = lDrawTotal + 1
        End If
    Next i
    Set dctCount = Nothing
    If lDrawTotal = 0 Then lDrawTotal = 1   'never divide by zero on a map with no background

    For i = UBound(avMapSource, 1) To LBound(avMapSource, 1) + 1 Step -1

        iBdgShpParentedID = LBound(avMapSource, 2): iBgdType = UBound(avMapSource, 2)
        
        If avMapSource(i, iBgdType) <> vbNullString _
           And Not dctDone.Exists(avMapSource(i, iBdgShpParentedID)) Then
            dctDone.Add avMapSource(i, iBdgShpParentedID), True
            
            eBgdType = avMapSource(i, iBgdType)
            '-- family filter : three families, each with its own flag (IsBgdTypeWanted, which the counting
            '   pass above also uses)
            If Not IsBgdTypeWanted(eBgdType, bInlandWaters, bLand, bBackdrop) Then GoTo NextMapSourceRow

            '-- Progress is reported per shape, in the inner loop below : the rows are few and
            '   wildly uneven - one ParentedID can carry thousands of freeforms, and the bar sat
            '   on it. Each row owns an equal slice of the segment and its shapes walk that slice
            lDrawDone = lDrawDone + 1
                        
            #If mxDEBUG Then
            dblStep = xdevNow
            #End If
            avShapes = Me.Parent.MapShapesDrawer.DrawFreeForm(avMapSource(i, iBdgShpParentedID), bDropArtefacts:=True)
            #If mxDEBUG Then
            pdblBgDraw = pdblBgDraw + xdevNow - dblStep
            #End If
            
            For j = LBound(avShapes, 1) To UBound(avShapes, 1)
                        
                #If mxDEBUG Then
                dblStep = xdevNow
                #End If
                sLayerID = cpMapIDsHandler.GetIDDefaultLayerIDFromDTypeTokenID(eBgdType & cpMapIDsHandler.SetSuffixBackgroundShapeSuffix, eBgdType)
                #If mxDEBUG Then
                pdblBgLayer = pdblBgLayer + xdevNow - dblStep
                #End If
            
'---- Adds shape to BackgroundShapes collection and _
      instantiates mxBackgroundShape properties inherited from mxMapShape except .LayerID plus .parent property

                Set oShape = avShapes(j, 1)
                #If mxDEBUG Then
                dblStep = xdevNow
                #End If
                oShape.Name = cpMapIDsHandler.MakeBgdShapeID(eBgdType, avMapSource(i, iBdgShpParentedID), j)
                #If mxDEBUG Then
                pdblBgName = pdblBgName + xdevNow - dblStep
                dblStep = xdevNow
                #End If
                
                Set mxBgdShp = Me.AddBgShape(oShape)
                #If mxDEBUG Then
                pdblBgAdd = pdblBgAdd + xdevNow - dblStep
                plBgShapes = plBgShapes + 1
                dblStep = xdevNow
                #End If


'---- Instantiates mxBackgroundShape own properties plus .LayerID
                With mxBgdShp
                    
                    '.LayerID
                    .LayerID = sLayerID
                    
                    '.BgdType
                    .BgdType = eBgdType
                    
                    'Background color, ZOrder and .BackFrameShape
                    With .BuiltInShapeObj
                    Select Case mxBgdShp.BgdType
                        Case peOBJ_MTYPES_BGSTYPE_FRAME
                            .Fill.ForeColor.RGB = vbWhite
                            Set Me.BackFrameShape = mxBgdShp.BuiltInShapeObj
                            Me.ParentMap.MapFormatter.SendToBack .Name
                        Case peOBJ_MTYPES_BGSTYPE_OCEAN
                            .Fill.ForeColor.RGB = RGB(179, 208, 235) 'N.B:constant
                            .Line.Weight = 0.025
                            If Me.BackFrameShape Is Nothing Then
                                Set Me.BackFrameShape = mxBgdShp.BuiltInShapeObj
                                Me.ParentMap.MapFormatter.SendToBack .Name
                            End If
                        Case peOBJ_MTYPES_BGSTYPE_LAKE
                            '-- Same water color as the ocean ; drawn after the sectors so
                            '   it sits above them naturally - no ZOrder, no BackFrameShape
                            .Fill.ForeColor.RGB = RGB(179, 208, 235) 'N.B:constant
                            .Line.Weight = 0.025
                            .Line.Visible = msoFalse
                        Case peOBJ_MTYPES_BGSTYPE_LAND
                            '-- Neutral grey, outlined : drawn over the sectors, unlike the neighbours (DrawNeighbourShapes)
                            .Fill.ForeColor.RGB = RGB(217, 217, 217) 'N.B:constant
                            .Line.ForeColor.RGB = RGB(166, 166, 166) 'N.B:constant
                            .Line.Weight = 0.025
                    End Select
                    End With
                    
                End With
                
                
                #If mxDEBUG Then
                pdblBgFmt = pdblBgFmt + xdevNow - dblStep
                #End If
                
                '-- Progress, at shape level. 0,79 of the segment and not 1 : DrawBackFrame takes
                '   the last fifth of the background phase. Same contract as CreateAllSectorShapes :
                '   the checkpoint lives under ProgressLocal's return, the only moment its
                '   DoEvents can have let the cancellation flag change
                lShapeDone = lShapeDone + 1
                If ThisWorkbook.Maps.ProgressLocal( _
                       0.79 * ((lDrawDone - 1) + j / UBound(avShapes, 1)) / lDrawTotal, _
                       sProgressText & lShapeDone) Then
                If ThisWorkbook.Maps.OperationCancelRequested Then _
                  Err.Raise peERR_ERRHDL_CODENBR_USERCANCELLED, "mxBackgroundShapes.DrawFromMapSource", _
                              ThisWorkbook.Maps.MapsLocalizer.GetText("MBX_USRWARNG_MSG_TEXT_OPERATIONCANCELLED")
                End If

            Next j
            
        End If
    
NextMapSourceRow:
    Next i
    
'---- Adds shapes to MapShapes collection
    Me.Parent.MapShapes.Update

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxBackgroundShapes.DrawFromMapSource", Err.Description, Erl

End Sub

'------------------------------------------------
'-- Purpose       : The credits text, in the map language, on one line or two : the product
'                   mention and the personal-use line the licence decides, then the data
'                   attribution - owed whatever the regime, and the longer of the two
'-- Prerequisites : none (a map crediting nothing answers empty, and nothing is drawn)
'-- Invoked       : Me>DrawCreditsBox
'-- Args          : bOneLine - True : the two parts on one line, separated by a middle dot ; False : one
'                   line each
'-- Returns       : the text ; or empty
'-- N.B           : the separator goes through Chr$ - a cp1252 middle dot written as a literal
'                   does not survive a linter that re-encodes the sources in UTF-8
'-- N.B           : the regime is asked to mxMapsLicence and to Nothing else : one seam
'------------------------------------------------
Private Function ComposeCreditsText(ByVal bOneLine As Boolean) As String

    On Error GoTo ErrH:

Dim sLang       As String
Dim sCredit     As String
Dim sLicence    As String
Dim sData       As String
Dim sRegime     As String
Dim sSep        As String

    sSep = " " & Chr$(183) & " "                'N.B:constant, middle dot
    sLang = Me.ParentMap.Language

'---- the data attribution : what IGN, EuroGeographics and the CC BY-SA authors require
    sCredit = Trim$(Me.ParentMap.Attribution)
    If Len(sCredit) = 0 Then sCredit = Trim$(Me.ParentMap.SourceCredit)
    If Len(sCredit) > 0 Then
        sData = ThisWorkbook.Maps.MapsLocalizer.GetText( _
                    "PJT_MAPCRDTS_OBJ_LBEL_DATASOURCE", sLang) & " : " & sCredit
        sLicence = Trim$(Me.ParentMap.Licence)
        If Len(sLicence) > 0 Then sData = sData & " (" & sLicence & ")"
    End If

'---- the regime : the product mention, then the personal-use line when no licence answers for
'     this copy, or the evaluation line under a trial code - a licensee whose licence does not
'     cover this release gets the mention back, never one of these lines
    With ThisWorkbook.Maps.MapsLicence
        If .ShowsProductMention Then
            sRegime = ThisWorkbook.Maps.MapsLocalizer.GetText( _
                          "PJT_MAPSLICN_OBJ_LBEL_PRODUCTMENTION", sLang)
        End If
        If .LicenceType = peOBJ_MXTPES_LICTYPE_TRIAL Then
            If Len(sRegime) > 0 Then sRegime = sRegime & sSep
            sRegime = sRegime & ThisWorkbook.Maps.MapsLocalizer.GetText( _
                                    "PJT_MAPSLICN_OBJ_LBEL_TRIALUNTIL", sLang) & " " & .UpdatesUntil
        ElseIf Not .IsValid Then
            If Len(sRegime) > 0 Then sRegime = sRegime & sSep
            sRegime = sRegime & ThisWorkbook.Maps.MapsLocalizer.GetText( _
                                    "PJT_MAPSLICN_OBJ_LBEL_PERSONALUSE", sLang)
        End If
    End With

    If Len(sData) > 0 And Len(sRegime) > 0 Then
        ComposeCreditsText = sRegime & IIf(bOneLine, sSep, vbLf) & sData
    Else
        ComposeCreditsText = sRegime & sData
    End If

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxBackgroundShapes.ComposeCreditsText", Err.Description, Erl

End Function

'----------------------------------------------------------
' Events (Class)
'----------------------------------------------------------

Private Sub Class_Initialize()
   Set ciBackgroundShapes = New Collection
End Sub
