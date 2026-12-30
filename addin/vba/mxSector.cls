VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "mxSector"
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
' Class name    : mxSector
' Hierarchy     : ThisWorkbook > mxMaps > mxMap > mxSectors > mxSector
' Purpose       : Embeds the properties of one sector (IDs, labels, level, group) and
'                 the localized resolution of its labels
' Depends on    : mxSectors, mxMap, mxMapIDsHandler, mxMapsLocalizer, mxMapSourceSheet
'
'------------------------------------------------------------------------------


'--------------------------------------
' Properties
'--------------------------------------
' Parent                                mxSectors                           Read-Write  : parent collection, write-once
' ParentMap                             mxMap                               Read-Write  : also wires MapIDsHandler
' MapIDsHandler                         mxMapIDsHandler                     Read-Only   : set through ParentMap
' InstanceUID                           String                              Read-Write  : unique instance ID ; equals ParentedID
' SourceGroupedID                       String                              Read-Write  : see liminal comments in mxMapIDsHandler
' GroupedID                             String                              Read-Write  : see liminal comments in mxMapIDsHandler
' ParentedID                            String                              Read-Write  : see liminal comments in mxMapIDsHandler
' SourceID                              String                              Read-Write  : see liminal comments in mxMapIDsHandler
' ParentSectorParentedID                String                              Read-Write  : parent sector ID when level > 1
' LongLabel                             String                              Read-Write  : native long label
' ShortLabel                            String                              Read-Write  : native short label
' GroupID                               String                              Read-Write  : see liminal comments in mxMapIDsHandler
' Level                                 String                              Read-Write  : sector level (Let keeps the numeric part)
' LevelLabel                            String                              Read-Write  : sector level label
' LonLatRefPoint                        String                              Read-Write  : reference point of the sector, as read from the source
' SvgAnchorPoint                        String                              Read-Write  : the anchor point, "x;y" in SVG coordinates, computed at the drawing
' Bbox                                  String                              Read-Write  : bounding box of the sector, as read from the source
'--------------------------------------

'--------------------------------------
' Methods
'--------------------------------------
' Public  GetLabel                      (Optional ByVal eSctLblSetting _
'                                        As peFCT_UFFRMT_LBLSETGS _
'                                        = peFCT_UFFRMT_LBLSETG_LONGLBL) As String      : localized label (long / short / level)
' Public  SetSvgAnchorPoint             (ByVal dblX As Double, _
'                                        ByVal dblY As Double)                          : stores the anchor point as "x;y"
' Public  GetSvgAnchorPoint             (ByRef dblX As Double, _
'                                        ByRef dblY As Double)                          : reads it back ; raises when the sector has none
'--------------------------------------

Option Explicit

'----- Class properties variables
Private cpParent                        As mxSectors
Private cpParentMap                     As mxMap
Private cpMapIDsHandler                 As mxMapIDsHandler
Private cpInstanceUID                   As String
Private cpGroupedID                     As String
Private cpSourceGroupedID               As String
Private cpParentedID                    As String
Private cpSourceID                      As String
Private cpGroupID                       As String
Private cpParentSectorParentedID        As String
Private cpLongLabel                     As String
Private cpShortLabel                    As String
Private cpLevel                         As String
Private cpLevelLabel                    As String
Private cpLonLatRefPoint                As String
Private cpSvgAnchorPoint                As String
Private cpBbox                          As String


'----------------------------------------------------------
' Properties
'----------------------------------------------------------

''''''''''''''
' Parent
''''''''''''''
Public Property Set Parent(ByVal mxParent As mxSectors)
    If (cpParent Is Nothing) Or (mxParent Is Nothing) Then Set cpParent = mxParent
End Property

Public Property Get Parent() As mxSectors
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
' SourceGroupedID
''''''''''''''
Public Property Let SourceGroupedID(ByVal sSourceGroupedID As String)
    cpSourceGroupedID = sSourceGroupedID
End Property

Public Property Get SourceGroupedID() As String
    SourceGroupedID = cpSourceGroupedID
End Property

''''''''''''''
' GroupedID
''''''''''''''
Public Property Let GroupedID(ByVal sGroupedID As String)
    cpGroupedID = sGroupedID
End Property

Public Property Get GroupedID() As String
    GroupedID = cpGroupedID
End Property

''''''''''''''
' ParentedID
''''''''''''''
Public Property Let ParentedID(ByVal sParentedID As String)
    cpParentedID = sParentedID
End Property

Public Property Get ParentedID() As String
    On Error GoTo ErrH:
    ParentedID = cpParentedID
    Exit Property
ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxSector.ParentedID", Err.Description, Erl
End Property

''''''''''''''
' SourceID
''''''''''''''
Public Property Let SourceID(ByVal sSourceID As String)
    cpSourceID = sSourceID
End Property

Public Property Get SourceID() As String
    SourceID = cpSourceID
End Property

''''''''''''''
' ParentSectorParentedID
''''''''''''''
Public Property Let ParentSectorParentedID(ByVal sParentSectorParentedID As String)
    cpParentSectorParentedID = sParentSectorParentedID
End Property

Public Property Get ParentSectorParentedID() As String
    ParentSectorParentedID = cpParentSectorParentedID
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
' GroupID
''''''''''''''
Public Property Let GroupID(ByVal sGroupID As String)
    cpGroupID = sGroupID
End Property

Public Property Get GroupID() As String
    On Error GoTo ErrH:
    GroupID = cpGroupID
    Exit Property
ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxSector.GroupID", Err.Description, Erl
End Property

''''''''''''''
' Level
''''''''''''''
Public Property Let Level(ByVal sLvl As String)
    cpLevel = sLvl
End Property

Public Property Get Level() As String
    Level = cpLevel
End Property

''''''''''''''
' LevelLabel
''''''''''''''
Public Property Let LevelLabel(ByVal sLevelLabel As String)
    cpLevelLabel = sLevelLabel
End Property

Public Property Get LevelLabel() As String
    LevelLabel = cpLevelLabel
End Property

''''''''''''''
' LonLatRefPoint
''''''''''''''
Public Property Let LonLatRefPoint(ByVal sLonLatRefPoint As String)
    cpLonLatRefPoint = sLonLatRefPoint
End Property

Public Property Get LonLatRefPoint() As String
    LonLatRefPoint = cpLonLatRefPoint
End Property

''''''''''''''
' SvgAnchorPoint
''''''''''''''
'-- the point a data shape is centred on, "x;y" in the source's SVG coordinates : computed at the drawing
'   on the path drawn (mxMapsSvgPaths>GetAnchorPoint, through Me>SetSvgAnchorPoint), saved with the map -
'   which must survive its source. Let : the backup's reading (mxSectors>Load)
Public Property Let SvgAnchorPoint(ByVal sSvgAnchorPoint As String)
    cpSvgAnchorPoint = sSvgAnchorPoint
End Property

Public Property Get SvgAnchorPoint() As String
    SvgAnchorPoint = cpSvgAnchorPoint
End Property

''''''''''''''
' Bbox
''''''''''''''
Public Property Let Bbox(ByVal sBbox As String)
    cpBbox = sBbox
End Property

Public Property Get Bbox() As String
    Bbox = cpBbox
End Property


'----------------------------------------------------------
'-- Purpose       : Localized label of the sector : delegates to the source's resolution rule, which
'                   reads the map's own matrix, then the code space of the sector's level, then falls
'                   back to the native label
'-- Prerequisites : Me>ParentMap is bound (source sheet and language readable)
'-- Invoked       : 12 procedures in 11 modules : mxSectorShape (2), mmodCustomRibbon (1),
'                   mxBackgroundShape (1), mxDataShape (1), mxDataShapeLabel (1), mxMap (1),
'                   mxMapShapeText (1), mxSectorShapes (1), mxUfCtrlEventsHGrpsModification (1),
'                   ufGroupsModification (1), ufShapesVisibility (1)
'-- Args          : eSctLblSetting = wanted label type (default : long label)
'-- Returns       : the localized text
'-- N.B           : a sector's level label is its level's title, resolved once per level
'                   (mxMap>MapLevels, built by mxMapLevels>Build) and never per sector
'----------------------------------------------------------
Public Function GetLabel( _
    Optional ByVal eSctLblSetting As peFCT_UFFRMT_LBLSETGS = peFCT_UFFRMT_LBLSETG_LONGLBL) As String

    On Error GoTo ErrH:

Dim sDfltTxt As String
Dim eTxtType As peOBJ_MAPSRC_TXTTYPES

    Select Case eSctLblSetting
        Case peFCT_UFFRMT_LBLSETG_LONGLBL
            eTxtType = peOBJ_MAPSRC_TXTTYPE_LONGLABEL
            sDfltTxt = Me.LongLabel
        Case peFCT_UFFRMT_LBLSETG_SHORTLBL
            eTxtType = peOBJ_MAPSRC_TXTTYPE_SHORTLABEL
            sDfltTxt = Me.ShortLabel
         Case peFCT_UFFRMT_LBLSETG_LEVELLABEL
            '-- a sector's level label is its level's title : resolved once per level (mxMap>MapLevels, built
            '   by mxMapLabels>Build), never per sector
            With Me.ParentMap
                If Not .MapLevels Is Nothing Then
                    If .MapLevels.Exists(Me.Level) Then GetLabel = .MapLevels(Me.Level): Exit Function
                End If
                GetLabel = .MapSourceSheet.GetLevelTitle(CInt(Me.Level), Me.LevelLabel, .Language)
            End With
            Exit Function
    End Select

    With Me.ParentMap
        '-- the table answers when it holds this sector ; a sector added after the build resolves
        '   live, exactly as the level branch above does
        If .MapLabels.HasSector(Me.ParentedID) Then
            GetLabel = .MapLabels.SectorLabel(Me.ParentedID, eSctLblSetting)
            Exit Function
        End If
        GetLabel = .MapSourceSheet.GetSectorLabel( _
            Me.ParentedID, Me.SourceID, CInt(Me.Level), sDfltTxt, eTxtType, .Language)
    End With

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxSector.GetLabel", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Stores the sector's anchor point, as the text "x;y" the backup saves
'-- Prerequisites : none
'-- Invoked       : mxSectorShapes>CreateAllSectorShapes
'-- Args          : dblX, dblY - the anchor point, in SVG coordinates (mxMapsSvgPaths>GetAnchorPoint)
'-- N.B           : 2 decimals, a point as the separator whatever the locale (Str$) : the text reads back
'                   with Val (Me>GetSvgAnchorPoint). A hundredth of an SVG unit is far below a sheet point on any map
'----------------------------------------------------------
Public Sub SetSvgAnchorPoint(ByVal dblX As Double, ByVal dblY As Double)

    On Error GoTo ErrH:

    cpSvgAnchorPoint = Trim$(Str$(Round(dblX, 2))) & ";" & Trim$(Str$(Round(dblY, 2)))

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxSector.SetSvgAnchorPoint", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Reads the sector's anchor point back from its text "x;y"
'-- Prerequisites : the sector is drawn : mxSectorShapes>CreateAllSectorShapes computes every drawn sector's
'                   anchor point (Me>SetSvgAnchorPoint), and the backup keeps it (mxSectors>Load)
'-- Invoked       : mxDataShape>SetPosition ; mxDataShapes>DrawDataShapes
'-- Args          : dblX, dblY - [out] the anchor point, in SVG coordinates (mxGeoSheetTransform>SvgToSheet
'                                brings it onto the sheet)
'-- N.B           : the contract is "the point exists" : every sector of a map is drawn, and a sector the
'                   drawing cannot anchor stops the drawing. An empty or malformed text raises : a box
'                   centre in its place would put a data shape where it does not belong without a word.
'                   Val reads the "." whatever the locale (Me>SetSvgAnchorPoint writes it so)
'----------------------------------------------------------
Public Sub GetSvgAnchorPoint(ByRef dblX As Double, ByRef dblY As Double)

    On Error GoTo ErrH:

Dim asParts() As String

    asParts = Split(cpSvgAnchorPoint, ";")
    If UBound(asParts) <> 1 Then _
        Err.Raise peERR_ERRHDL_CODENBR_UNEXPECTEDACTION, "mxSector.GetSvgAnchorPoint", _
                  "No or malformed anchor point for sector " & Me.ParentedID & " : '" & cpSvgAnchorPoint & "'"
    If Len(Trim$(asParts(0))) = 0 Or Len(Trim$(asParts(1))) = 0 Then _
        Err.Raise peERR_ERRHDL_CODENBR_UNEXPECTEDACTION, "mxSector.GetSvgAnchorPoint", _
                  "Malformed anchor point for sector " & Me.ParentedID & " : '" & cpSvgAnchorPoint & "'"

    dblX = Val(asParts(0))
    dblY = Val(asParts(1))

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxSector.GetSvgAnchorPoint", Err.Description, Erl

End Sub

'----------------------------------------------------------
' Events (Class)
'----------------------------------------------------------

Private Sub Class_Initialize()
    #If mxDEBUG Then
    plSectorInstances = plSectorInstances + 1
    #End If
End Sub

Private Sub Class_Terminate()
    #If mxDEBUG Then
    plSectorInstances = plSectorInstances - 1
    #End If
End Sub

