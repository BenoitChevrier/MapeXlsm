VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "mxMapsSvgImport"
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
' Class name    :   mxMapsSvgImport
' Hierarchy     :   ThisWorkbook > mxMaps > mxMapsSvgImport
' Purpose       :   Turns a mapshaper-exported SVG (plus its optional labels CSV and
'                   "-info" blocks) into the rows of a MapeXlsm map-source table :
'                   provider file -> mapshaper -> SVG -> [this class]
'                   -> ControlNewMapSourceSheet -> TestMapDrawing -> import.
' Depends on    :   mxMapSourceSheet, mxMaps, mxMapsProjections, mxMapsLocalizer,
'                   ThisWorkbook, fmodErrorsFunctions, fmodFilesFunctions,
'                   ufSvgImportWizard, ufSourceGeoreferencing, ufProgressBar
' N.B           :   No regex and no external reference : Mac-safe. The class holds no
'                   state - every procedure takes what it needs, so nothing to release.
'                   Boundary : this class parses, mxMapSourceSheet writes.
'
'------------------------------------------------------------------------------


'--------------------------------------
' Enumerations
'--------------------------------------
' Public Enum peOBJ_SVGIMP_CHECKS                                                       : verdict of CheckSvgFormat on the shape of an SVG
'--------------------------------------

'--------------------------------------
' Methods
'--------------------------------------
' === Entry points ===
' Public  ImportSvgInteractive          (ByVal mxSrcSht As mxMapSourceSheet)            : collects in ufSvgImportWizard, imports, then writes the georeferencing
' Public  ImportSvgToMapSource          (ByVal mxSrcSht As mxMapSourceSheet, ByVal vSvg, _
'                                        ByVal sLevelLabels As String, [vSectrsLabels], _
'                                        [bFrame], [lMaxCell], [sGroupSpec])            : parses the SVG(s) and fills the source table
'
' === Source-row building ===
' Private AddBackgroundRows             (cRows, sRawSerial, sLabel, sLevelLabel, _
'                                                            eBgdType, sPath, lMaxCell) : emits the rows of one background entry
' Private MakeRow                       (ParamArray avTmp()) As Variant                 : builds one source-row array
' Private SplitCoord                    (sPath, lMax) As Collection                     : splits a path into cell-sized chunks
' Private BuildLabelMap                 (avLabels) As gpcDictionary                     : code -> (label, reference point, bbox, group) lookup
'
' === SVG reading ===
' Public  CheckSvgFormat                (ByVal sSvg As String, _
'                                        ByRef sDetail As String) As peOBJ_SVGIMP_CHECKS: the shape the import reads, checked at the pick
' Private CountOccurrences              (sText, sWhat) As Long                          : occurrences of a literal, InStr walk
' Private GetAttribute                  (sTag, sName) As String                         : one attribute value out of a start tag
' Private NormalizePath                 (sPath) As String                               : spaces around every command letter
' Private FrameRect                     (sSvg) As String                                : frame rectangle path from the viewBox
' Private SvgViewBox                    (sSvg, dblMinX, dblMinY, dblW, dblH) As Boolean : viewBox values
' Private SvgContentBounds              (sSvg, dblXmin, dblYmin, _
'                                                          dblXmax, dblYmax) As Boolean : bbox of every drawn path
' Private SvgLayerBounds                (sSvg, sLayerID, dblXmin, dblYmin, _
'                                                          dblXmax, dblYmax) As Boolean : bbox of one layer's paths'
' === SVG transforms ===
' Private PathMatrices                  (ByVal sSvg As String, _
'                                        ByRef lUnreadable As Long) As gpcDictionary    : net transform of every transformed path, keyed by its tag position
' Private ParseTransform                (ByVal sValue As String, _
'                                        ByRef vMatrix As Variant) As Boolean           : one transform attribute as a matrix ; False when unreadable
' Private ComposeMatrix                 (ByVal vLeft As Variant, _
'                                        ByVal vRight As Variant) As Variant            : vLeft x vRight, the right one applied first
' Private IdentityMatrix                () As Variant                                   : the matrix that moves nothing
' Private IsIdentityMatrix              (ByVal vMatrix As Variant) As Boolean           : True when the matrix moves nothing
' Private TransformPath                 (ByVal sPath As String, ByVal vMatrix As Variant, _
'                                        ByRef sOut As String) As Boolean               : a path with its matrix applied ; False when it cannot carry it
' Private DotNumber                     (ByVal dblValue As Double) As String            : a number written with a dot, whatever the locale
'
' === File readers ===
' Public  ReadLabelsCsvUtf8             (sPath, [bWithGroup]) As Variant                : mapshaper labels CSV as a 2D array
'
' === Mapshaper "-info" parsers ===
' Public  ParseMapshaperBounds          (sInfo, dblWest, dblSouth, dblEast, dblNorth) _
'                                                                         As Boolean    : WGS84 bounds
' Public  ParseMapshaperProjParams      (sInfo, dblLon0, dblLat0, _
'                                                dblLat1, dblLat2, dblEcc2) As Boolean  : projection parameters
' Public  ParseMapshaperProjectedBounds (sInfo, dblXmin, dblYmin, dblXmax, dblYmax, _
'                                                             dblX0, dblY0) As Boolean  : projected bounds
' Private FirstFourNumbers              (ByVal sTail As String, _
'                                        ByRef adbOut() As Double) As Boolean           : the first four numbers of a text, mapshaper's "xmin ymin xmax ymax" order
' Public  ParseMapshaperLayerBounds     (ByVal sInfo As String, _
'                                        ByVal sLayerName As String, _
'                                        ByRef dblXmin As Double, _
'                                        ByRef dblYmin As Double, _
'                                        ByRef dblXmax As Double, _
'                                        ByRef dblYmax As Double) As Boolean            : the projected bounds of one named mapshaper layer, read from the -info dump
' Public  ParseAnnotatedBox             (ByVal sInfo As String, _
'                                        ByVal sKey As String, _
'                                        ByRef dblX1 As Double, _
'                                        ByRef dblY1 As Double, _
'                                        ByRef dblX2 As Double, _
'                                        ByRef dblY2 As Double) As Boolean              : reads a four-number box annotated in a ProjectionInfo, e.g
' Public  ComputeDrawnProjectedBounds   (sSvg, sInfo, dblDXmin, dblDYmin, dblDXmax, _
'                                        dblDYmax, [dblSvgX1], [dblSvgY1], [dblSvgX2], _
'                                                               [dblSvgY2]) As Boolean  : projected bounds of what is actually drawn, and its SVG box
' Public  ExtractProjectedProj4         (sInfo) As String                               : the projected proj4 string, on one line
' Public  ApplySvgGeoreferencing        (mxSrcSht, sSvgText, sInfo, [sDrawnSvgText], _
'                                        [sDrawnLayerID]) As Boolean                    : georeferences a source from its SVG and -info - both authoring paths
' Private Proj4Num                      (sInfo, sKey) As Double                         : one numeric proj4 token
'
' === Localization ===
' Private GetText                       (sTextID) As String                             : MapsLocalizer wrapper
'--------------------------------------


Option Explicit

'---- Class constants
'     CheckSvgFormat refuses an SVG once editor ids ("path1234") reach this share of its ids
Private Const clSVGCHECK_EDITORIDS_PERCENT As Long = 10
'     CheckSvgFormat names at most this many codes read at another depth than the rest of the file
Private Const clSVGCHECK_DEPTH_EXAMPLES As Long = 3
'     TransformPath rounds what it writes to this many decimals : the source files carry 4 to 5, and a
'     sector a few hundred units wide loses nothing visible at 1/10 000
Private Const ciSVGTRANSFORM_DECIMALS As Integer = 4
'     the path ids of the combo SVG that name a background layer, not a sector. xdevMapshaper writes them :
'     keep both in sync
Private Const csSVGSENTINEL_PREFIX As String = "__"
Private Const csSVGSENTINEL_OCEAN  As String = "__OCEAN__"
Private Const csSVGSENTINEL_LAKE   As String = "__LAKE__"
Private Const csSVGSENTINEL_RIVER  As String = "__RIVER__"
Private Const csSVGSENTINEL_LAND   As String = "__LAND__"

'----------------------------------------------------------
' Public enumerations
'----------------------------------------------------------

'---- Class enums
'     Verdict of CheckSvgFormat. ufSvgImportWizard lists a warned file, never a refused one
Public Enum peOBJ_SVGIMP_CHECKS
    peOBJ_SVGIMP_CHECK_OK = 0  'the shape mapshaper writes : one path per sector, its code in its id
    peOBJ_SVGIMP_CHECK_WARNED  'importable, but anonymous paths, editor ids, unapplied transforms, other shapes or codes at another depth get lost, shifted or misread
    peOBJ_SVGIMP_CHECK_REFUSED 'no id at all, or editor ids for codes : no usable sector would come out
End Enum


'----------------------------------------------------------
' Methods
'----------------------------------------------------------

'--------------------------
' Entry points
'--------------------------

'----------------------------------------------------------
'-- Purpose       : Interactive SVG import into the source sheet being authored : collects every
'                   input in ufSvgImportWizard - the georeferencing included, gathered there through
'                   ufSourceGeoreferencing or declined -, optionally reads a labels CSV, fills the
'                   table, then writes the georeferencing
'-- Prerequisites : mxSrcSht points at the sheet being authored
'-- Invoked       : mmodCustomRibbon>RCbImportSvgToSource
'-- Args          : mxSrcSht - the map-source sheet to fill
'-- N.B           : groups (columns K/L) are authored by hand after the import ;
'                   columns E/F are derived by mxMapSourceSheet>WriteDerivedIDs
'-- N.B           : the "-info" is not asked here : ufSourceGeoreferencing reads it whole and writes it
'                   through ApplySvgGeoreferencing, as the scripted import does
'----------------------------------------------------------
Public Sub ImportSvgInteractive(ByVal mxSrcSht As mxMapSourceSheet)

    On Error GoTo ErrH:

Dim vFiles      As Variant, vLabels As Variant
Dim sLevels     As String, sCsv As String
Dim sInfo       As String, sSvgText As String
Dim bFrame      As Boolean, bGeocoding As Boolean

'---- Gets every input at once, then reads the collection and releases the form. The wizard collects
'     and writes nothing : it must be closed before anything below runs, since ImportSvgToMapSource
'     owns ufProgressBar and a modeless bar cannot show while a modal form is up (#401). The reads
'     happen while the form is only hidden - see ufSvgImportWizard>UserForm_QueryClose
    ufSvgImportWizard.Show
    If Not ufSvgImportWizard.Confirmed Then
        Unload ufSvgImportWizard
        Exit Sub
    End If
    vFiles = ufSvgImportWizard.SvgPaths
    sLevels = ufSvgImportWizard.LevelLabels
    bFrame = ufSvgImportWizard.WithFrame
    sCsv = ufSvgImportWizard.LabelsCsvPath
    sInfo = ufSvgImportWizard.InfoText          '"" when georeferencing was declined
    sSvgText = ufSvgImportWizard.SvgText        'the first SVG, read once by the wizard
    bGeocoding = ufSvgImportWizard.GeocodingWanted
    Unload ufSvgImportWizard
    
'---- the Import button opens on nothing less than these two : a confirmation without them is a
'     broken contract, not a user choice
    If Not IsArray(vFiles) Then _
        Err.Raise peERR_ERRHDL_CODENBR_SVGIMPORTINCOMPLETE, "mxMapsSvgImport.ImportSvgInteractive", _
            "the wizard confirmed an import without a single SVG file."
    If Len(sLevels) = 0 Then _
        Err.Raise peERR_ERRHDL_CODENBR_SVGIMPORTINCOMPLETE, "mxMapsSvgImport.ImportSvgInteractive", _
            "the wizard confirmed an import without a single level label."

'---- vLabels : optional mapshaper CSV (code | reference point | bbox | name), read as UTF-8
    If Len(sCsv) > 0 Then vLabels = ReadLabelsCsvUtf8(sCsv)


'---- Fills the source sheet (G:J + M:Q ; E/F derived ; K/L manual)
    ImportSvgToMapSource mxSrcSht, vFiles, sLevels, vLabels, bFrame

'---- Georeferencing, written here : the wizard and ufSourceGeoreferencing collect, this writes.
'     Calibrated on the first SVG - the level of a sector comes from the depth of its ID, not from
'     the file order, and the SVGs of one mapshaper session share their projection : export the
'     levels with the same bounds. The step is never left open : the wizard's Import button stays
'     shut until the georeferencing is either set or explicitly declined
    If Len(sInfo) > 0 Then
        '-- ufSourceGeoreferencing ran the very same tests on this very text : a refusal here is a
        '   broken contract, not a user choice
        If Not Me.ApplySvgGeoreferencing(mxSrcSht, sSvgText, sInfo) Then _
            Err.Raise peERR_ERRHDL_CODENBR_GEOREFERENCINGFAILED, "mxMapsSvgImport.ImportSvgInteractive", _
                "The -info calibrated the SVG when evaluated, and no longer does when written."
        '-- an unticked geocoding keeps the projection : a source keeps it for drawing, geocoded or not
        If Not bGeocoding Then mxSrcSht.SetSettingsGeocodingIsAvailable False
    Else
        mxSrcSht.SetSettingsGeocodingIsAvailable False
    End If

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsSvgImport.ImportSvgInteractive", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Parses an SVG (paths carrying id="CODE") and fills the target sheet's
'                   source table in the Coord_* format
'-- Prerequisites : SVG exported by mapshaper with id-field=<uniform-length code>
'-- Invoked       : Me>ImportSvgInteractive ; xdevMapshaper>BuildSourceFromGeoJson
'-- Args          : mxSrcSht      - the map-source sheet to fill
'                   vSvg          - path, or array of paths, to the .svg(s)
'                   sLevelLabels  - level labels, "|"-separated, column M
'                   vSectrsLabels - optional array : code | name | reference point | bbox
'                   bFrame        - also add a background rectangle built from the viewBox
'                   lMaxCell      - max characters per coordinates cell (default 32000)
'-- N.B           : the SVG transforms are applied (Me>PathMatrices, >TransformPath) : a path is imported
'                   where it is drawn, its own transform and those of its groups composed. A mapshaper
'                   export carries none
'-- N.B           : the sentinels of the combo SVG (__OCEAN__, __LAKE__, __RIVER__, __LAND__) become
'                   background rows, not sectors. The many paths of an overlay layer (hundreds of lakes on
'                   a world map) are concatenated into one logical entry, and DrawFreeForm makes one shape
'                   per sub-path. The ocean stays single : a second __OCEAN__ path raises
'----------------------------------------------------------
Public Sub ImportSvgToMapSource( _
    ByVal mxSrcSht As mxMapSourceSheet, _
    ByVal vSvg As Variant, _
    ByVal sLevelLabels As String, _
    Optional ByVal vSectrsLabels As Variant, _
    Optional ByVal bFrame As Boolean = False, _
    Optional ByVal lMaxCell As Long = 32000, _
    Optional ByVal sGroupSpec As String = "")

    On Error GoTo ErrH:

Dim oTargetSht      As Worksheet
Dim dctLabels       As gpcDictionary
Dim dctMatrices     As gpcDictionary
Dim cRows           As Collection
Dim asLvl()         As String, asSeg() As String
Dim vFiles          As Variant, vFile As Variant
Dim vParent         As Variant, vChunk As Variant
Dim vFeat           As Variant
Dim sAll            As String, sTag As String, sPathData As String, sFrameSvg As String
Dim sParentedID     As String
Dim sShortLbl       As String, sLongLbl As String
Dim sLonLatRefPoint As String, sBbox As String
Dim sLvl            As String, sSep As String
Dim sRect           As String, sBgCode As String
Dim sOceanPath      As String, sLakesPath As String
Dim sRiversPath     As String, sLandPath As String
Dim sTransformed    As String
Dim sMapLanguage    As String
Dim sBgdLevelLabel  As String
Dim lUnreadable     As Long
Dim lDepth          As Long
Dim lPathStart      As Long, lTagEnd As Long
Dim lSctrsCount     As Long
Dim bFirstChunk     As Boolean
Dim eBgType         As peOBJ_MTYPES_BGSTYPES

Dim sProgressText   As String
Dim lPercent        As Long, lLastPercent As Long
Dim lSvgLen         As Long


    sSep = ThisWorkbook.PROJECTSTRINGSPLITTER
    Set oTargetSht = mxSrcSht.RequiredSourceSheet
    Set cRows = New Collection
    Set dctLabels = BuildLabelMap(vSectrsLabels)
    asLvl = Split(sLevelLabels, "|") 'labels by level

    '-- group spec : "FIELD" (auto IDs G01..) or "FIELD:Val=ID|Val=ID" (explicit IDs).
    '   dctGrpMap Nothing = auto mode ; unmapped values fall back to the default group
    Dim dctGrpMap As gpcDictionary, dctGrpAuto As gpcDictionary
    Dim sGrpID As String, sGrpLbl As String, sGrpVal As String
    Dim asMap() As String, asPair() As String
    Dim lColon As Long, lGrpAuto As Long, k As Long
    Set dctGrpAuto = New gpcDictionary
    dctGrpAuto.CompareMode = TextCompare
    lColon = InStr(sGroupSpec, ":")
    If lColon > 0 Then
        Set dctGrpMap = New gpcDictionary
        dctGrpMap.CompareMode = TextCompare
        asMap = Split(Mid$(sGroupSpec, lColon + 1), "|")
        For k = LBound(asMap) To UBound(asMap)
            asPair = Split(asMap(k), "=")
            If UBound(asPair) = 1 Then dctGrpMap(Trim$(asPair(0))) = Trim$(asPair(1))
        Next k
    End If

'---- ProgressBar : a 35 000-sector SVG takes minutes to parse, and a silent wait reads as
'     a freeze. This procedure owns the bar, so it closes it on success and on failure
    With ufProgressBar
        .SetUfAppearanceOnLoading
        .Show vbModeless
    End With
    ufProgressBar.UpdateProgressBar 0
    sProgressText = "Import..." 'ThisWorkbook.Maps.MapsLocalizer.GetText("UFM_UFPRGSBR_MSG_TEXT_IMPORTINPROGRESS")
    ufProgressBar.AddMessage sProgressText
    lLastPercent = -1
    
    If IsArray(vSvg) Then vFiles = vSvg Else vFiles = Array(vSvg)   'path or array of paths

    For Each vFile In vFiles

        sAll = ReadWholeFile(CStr(vFile))
        lSvgLen = Len(sAll)
        '-- the net transform of every transformed path : an empty answer for a mapshaper export.
        '   An unreadable one is left out - CheckSvgFormat has warned
        Set dctMatrices = PathMatrices(sAll, lUnreadable)
        If Len(sFrameSvg) = 0 Then sFrameSvg = sAll 'first SVG gives the frame viewBox
        lPathStart = InStr(1, sAll, "<path", vbBinaryCompare)

        Do While lPathStart > 0

            lTagEnd = InStr(lPathStart, sAll, ">")
            If lTagEnd = 0 Then Exit Do
            sTag = Mid$(sAll, lPathStart, lTagEnd - lPathStart + 1)
            sPathData = GetAttribute(sTag, "d")
            sParentedID = GetAttribute(sTag, "id") 'ParentedID is the sector main ID
            '-- where the path is drawn, not where its numbers say : a path the matrix cannot ride
            '   (arc, H/V under a rotation) stays as written - CheckSvgFormat has warned
            If dctMatrices.Exists(lPathStart) Then
                If TransformPath(sPathData, dctMatrices(lPathStart), sTransformed) Then sPathData = sTransformed
            End If

            Select Case sParentedID

                Case csSVGSENTINEL_OCEAN
                    '-- One ocean only : the drawing handles it as a single shape
                    If Len(sOceanPath) > 0 Then _
                        Err.Raise peERR_ERRHDL_CODENBR_SVGOCEANNOTUNIQUE, "mxMapsSvgImport.ImportSvgToMapSource", _
                            "The SVG holds more than one ocean path (" & csSVGSENTINEL_OCEAN & ") : a source carries a single ocean."
                    sOceanPath = NormalizePath(sPathData)
                    
                Case csSVGSENTINEL_LAKE
                    '-- Sub-paths are joined by a space : "Z" and "M" glued together would
                    '   read as the unknown token "ZM" and wreck the freeform
                    sLakesPath = sLakesPath & IIf(Len(sLakesPath) > 0, " ", vbNullString) & NormalizePath(sPathData)

                Case csSVGSENTINEL_RIVER
                    sRiversPath = sRiversPath & IIf(Len(sRiversPath) > 0, " ", vbNullString) & NormalizePath(sPathData)

                Case csSVGSENTINEL_LAND
                    sLandPath = sLandPath & IIf(Len(sLandPath) > 0, " ", vbNullString) & NormalizePath(sPathData)

                Case Else

                    If Len(sParentedID) > 0 Then

                        lSctrsCount = lSctrsCount + 1

                        '-- Depth and short label are read off the cumulative ParentedID
                        asSeg = Split(sParentedID, sSep)
                        lDepth = UBound(asSeg) + 1
                        sShortLbl = asSeg(UBound(asSeg))

                        '-- Parent : the parent's own raw code, authoring-friendly in column H
                        If lDepth = 1 Then
                            vParent = Empty
                        Else
                            vParent = asSeg(UBound(asSeg) - 1)
                        End If

                        '-- Level label : the last one is reused beyond the declared depth
                        If lDepth - 1 <= UBound(asLvl) Then sLvl = asLvl(lDepth - 1) Else sLvl = asLvl(UBound(asLvl))

                        '-- Long label, reference point and bbox come from the labels CSV, feature-level
                        sLongLbl = vbNullString: sLonLatRefPoint = vbNullString: sBbox = vbNullString
                        vFeat = Empty
                        If dctLabels.Exists(sParentedID) Then vFeat = dctLabels(sParentedID)
                        If IsArray(vFeat) Then
                            sLongLbl = CStr(vFeat(0)): sLonLatRefPoint = CStr(vFeat(1)): sBbox = CStr(vFeat(2))
                        End If
                        If Len(sLongLbl) = 0 Then sLongLbl = sShortLbl

                        '-- Group ID / label from the feature's group value : explicit map
                        '   wins ; auto mode mints G01.. in encounter order ; empty or
                        '   unmapped -> default group (K/L left blank, WriteDerivedIDs
                        '   prefixes with G00)
                        sGrpID = vbNullString: sGrpLbl = vbNullString
                        sGrpVal = vbNullString
                        If IsArray(vFeat) Then If UBound(vFeat) >= 3 Then sGrpVal = CStr(vFeat(3))
                        If Len(sGroupSpec) > 0 And Len(sGrpVal) > 0 Then
                            If dctGrpMap Is Nothing Then
                                If Not dctGrpAuto.Exists(sGrpVal) Then
                                    lGrpAuto = lGrpAuto + 1
                                    dctGrpAuto.Add sGrpVal, "G" & Format$(lGrpAuto, "00")
                                End If
                                sGrpID = dctGrpAuto(sGrpVal): sGrpLbl = sGrpVal
                            ElseIf dctGrpMap.Exists(sGrpVal) Then
                                sGrpID = dctGrpMap(sGrpVal): sGrpLbl = sGrpVal
                            End If
                        End If

                        '-- One row per chunk ; reference point and bbox ride on the first chunk only
                        sPathData = NormalizePath(sPathData)
                        bFirstChunk = True
                        For Each vChunk In SplitCoord(sPathData, lMaxCell)
                            cRows.Add MakeRow(sShortLbl, vParent, sShortLbl, sLongLbl, _
                                              sGrpID, sGrpLbl, sLvl, Empty, _
                                              IIf(bFirstChunk, sLonLatRefPoint, vbNullString), _
                                              IIf(bFirstChunk, sBbox, vbNullString), CStr(vChunk))
                            bFirstChunk = False
                        Next vChunk

                    End If

            End Select
            
            '-- The position in the SVG text is a free and faithful progress proxy : no
            '   pre-count pass, and paths are evenly spread through the file
            If lSvgLen > 0 Then
                lPercent = Int(100 * lPathStart / lSvgLen)
                If lPercent <> lLastPercent Then
                    lLastPercent = lPercent
                    ufProgressBar.UpdateLastMessage sProgressText & lSctrsCount
                    ufProgressBar.UpdateProgressBar lPathStart / lSvgLen
                End If
            End If

            lPathStart = InStr(lTagEnd + 1, sAll, "<path", vbBinaryCompare)

        Loop

    Next vFile


'---- Background entries. Same pattern as the frame : G = raw code, column O filled, so
'     WriteDerivedIDs pads the ID and assigns the background group ; H and M stay empty.
'     Every path goes through SplitCoord - an overlay concatenation, and a complex ocean
'     limb, can exceed the cell limit on their own
'     The labels are written in the map language, or in English when the strings table lacks it
    sMapLanguage = mxSrcSht.GetSettingsMapLanguage
    With ThisWorkbook.Maps.MapsLocalizer
        sBgdLevelLabel = .GetText("PJT_LAYERIDS_OBJ_LBEL_BGDLEVEL", sMapLanguage)
        AddBackgroundRows cRows, "02", .GetText("PJT_LAYERIDS_OBJ_LBEL_OCEAN", sMapLanguage), sBgdLevelLabel, _
            peOBJ_MTYPES_BGSTYPE_OCEAN, sOceanPath, lMaxCell
        AddBackgroundRows cRows, "03", .GetText("PJT_LAYERIDS_OBJ_LBEL_LAKES", sMapLanguage), sBgdLevelLabel, _
            peOBJ_MTYPES_BGSTYPE_LAKE, sLakesPath, lMaxCell
        AddBackgroundRows cRows, "04", .GetText("PJT_LAYERIDS_OBJ_LBEL_RIVERS", sMapLanguage), sBgdLevelLabel, _
            peOBJ_MTYPES_BGSTYPE_RIVER, sRiversPath, lMaxCell
        AddBackgroundRows cRows, "05", .GetText("PJT_LAYERIDS_OBJ_LBEL_LAND", sMapLanguage), sBgdLevelLabel, _
            peOBJ_MTYPES_BGSTYPE_LAND, sLandPath, lMaxCell
    End With
    
    If bFrame Then
        sRect = FrameRect(sFrameSvg)
        If Len(sRect) > 0 Then
            '-- The synthetic frame doubles as the ocean when no source ocean was imported
            eBgType = IIf(mxSrcSht.GetSettingsBackgroundDefaultType = peOBJ_MTYPES_BGSMODE_FRAME, _
                          peOBJ_MTYPES_BGSTYPE_FRAME, peOBJ_MTYPES_BGSTYPE_OCEAN)
            sBgCode = Left$(ThisWorkbook.Maps.BackgroundGroupID, 1) & "01"      'raw background code (single frame)
            cRows.Add MakeRow(sBgCode, Empty, sBgCode, _
                ThisWorkbook.Maps.MapsLocalizer.GetText("PJT_LAYERIDS_OBJ_LBEL_FRAME", sMapLanguage), _
                Empty, Empty, sBgdLevelLabel, CStr(eBgType), Empty, Empty, sRect)
        End If
    End If

    ufProgressBar.UpdateLastMessage sProgressText & lSctrsCount
    ufProgressBar.UpdateProgressBar 1
    
'---- The module parses, the source sheet writes
    mxSrcSht.WriteRows oTargetSht, cRows

    Unload ufProgressBar

    Exit Sub

ErrH:
    Unload ufProgressBar
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsSvgImport.ImportSvgToMapSource", Err.Description, Erl

End Sub

'--------------------------
' Source-row building
'--------------------------

'----------------------------------------------------------
'-- Purpose       : Emits the source rows of one background entry : the first chunk carries
'                   the raw code and the background type, continuation chunks (prefixed "&",
'                   see SplitCoord) carry coordinates only. No-op when the path is empty
'-- Prerequisites : none
'-- Invoked       : Me>ImportSvgToMapSource
'-- Args          : cRows      - the rows collection being built
'                   sRawSerial - 2-digit raw code ("02" ocean, "03" lakes...)
'                   sLabel      - display label, in the map language
'                   sLevelLabel - level label of the background rows, in the map language
'                   eBgdType   - background type
'                   sPath      - normalized path(s)
'                   lMaxCell   - cell character limit
'-- N.B           : the type is written on every row of the block, continuation rows
'                   included : WriteDerivedIDs hangs the background group on it, and a
'                   continuation without a type falls back to the sector group, which splits
'                   the object across two GroupedIDs and fails the short-label uniqueness check
'----------------------------------------------------------
Private Sub AddBackgroundRows(ByVal cRows As Collection, ByVal sRawSerial As String, _
    ByVal sLabel As String, ByVal sLevelLabel As String, ByVal eBgdType As peOBJ_MTYPES_BGSTYPES, _
    ByVal sPath As String, ByVal lMaxCell As Long)

    On Error GoTo ErrH:

Dim sCode   As String
Dim vChunk  As Variant

    If Len(sPath) = 0 Then Exit Sub

    sCode = Left$(ThisWorkbook.Maps.BackgroundGroupID, 1) & sRawSerial

    For Each vChunk In SplitCoord(sPath, lMaxCell)
        cRows.Add MakeRow( _
          sCode, Empty, sCode, sLabel, Empty, Empty, sLevelLabel, CStr(eBgdType), Empty, Empty, CStr(vChunk))
    Next vChunk

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsSvgImport.AddBackgroundRows", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Builds one source-row array out of its values
'-- Prerequisites : none
'-- Invoked       : Me>AddBackgroundRows, >ImportSvgToMapSource
'-- Args          : avTmp - the row values, in source-column order
'-- Returns       : a 1-based array of the values
'----------------------------------------------------------
Private Function MakeRow(ParamArray avTmp() As Variant) As Variant

    On Error GoTo ErrH:

Dim avRow() As Variant
Dim i       As Long

    ReDim avRow(1 To UBound(avTmp) + 1)
    For i = 0 To UBound(avTmp)
        avRow(i + 1) = avTmp(i)
    Next i

    MakeRow = avRow

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsSvgImport.MakeRow", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Splits a normalized path into chunks of at most lMax characters, cutting
'                   at spaces only
'-- Prerequisites : the path went through NormalizePath (a space around every command letter)
'-- Invoked       : Me>AddBackgroundRows, >ImportSvgToMapSource
'-- Args          : sPath - the normalized path ; lMax - character limit per chunk
'-- Returns       : a Collection of chunks, empty when the path is empty
'-- N.B           : continuation chunks start with "&". mxMapsSvgPaths>MergeCoordRows strips it and
'                   raw-concatenates, so chunk0 + strip(chunk1) + ... reproduces the input
'                   exactly - which is why the cut may only happen on a space
'----------------------------------------------------------
Private Function SplitCoord(ByVal sPath As String, ByVal lMax As Long) As Collection

    On Error GoTo ErrH:

Dim cChunks         As Collection
Dim sPathSeg        As String
Dim lPathLen        As Long, lRemainingLen As Long
Dim lPos            As Long, lEndPos As Long, lSpacePos As Long
Dim bFirst          As Boolean

    Set cChunks = New Collection
    lPathLen = Len(sPath)
    If lPathLen = 0 Then Set SplitCoord = cChunks: Exit Function

    lPos = 1: bFirst = True
    Do While lPos <= lPathLen
        lRemainingLen = lPathLen - lPos + 1
        If lRemainingLen <= lMax Then
            lEndPos = lPathLen + 1
        Else
            lSpacePos = InStrRev(sPath, " ", lPos + lMax - 1)
            If lSpacePos <= lPos Then lEndPos = lPos + lMax Else lEndPos = lSpacePos
        End If
        sPathSeg = Mid$(sPath, lPos, lEndPos - lPos)
        If bFirst Then
            cChunks.Add sPathSeg: bFirst = False
        Else
            cChunks.Add "&" & sPathSeg
        End If
        lPos = lEndPos
    Loop

    Set SplitCoord = cChunks

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsSvgImport.SplitCoord", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Builds the feature lookup used to label the imported sectors
'-- Prerequisites : none
'-- Invoked       : Me>ImportSvgToMapSource
'-- Args          : avLabels - a Range, a 2D array, or nothing at all
'-- Returns       : a dictionary keyed by source code, each item an array
'                   (name, reference point, bbox) ; empty when no labels were provided
'-- N.B           : duplicate codes are silently skipped - the first one wins
'----------------------------------------------------------
Private Function BuildLabelMap(ByVal avLabels As Variant) As gpcDictionary

    On Error GoTo ErrH:

Dim cMap    As gpcDictionary
Dim avTmp   As Variant
Dim sCode   As String
Dim i       As Long

    Set cMap = New gpcDictionary
    cMap.CompareMode = TextCompare
    If IsObject(avLabels) Then
        If Not (avLabels Is Nothing) Then avTmp = avLabels.Value
    ElseIf IsArray(avLabels) Then
        avTmp = avLabels
    End If

    If IsArray(avTmp) Then
        For i = 1 To UBound(avTmp, 1)
            sCode = Trim$(CStr(avTmp(i, 1)))
            '-- the first row wins on a duplicate code
            If Len(sCode) > 0 Then
                If Not cMap.Exists(sCode) Then _
                    cMap.Add sCode, Array(CStr(avTmp(i, 2)), CStr(avTmp(i, 3)), CStr(avTmp(i, 4)), _
                        IIf(UBound(avTmp, 2) >= 5, CStr(avTmp(i, 5)), vbNullString))
            End If
        Next i
    End If

    Set BuildLabelMap = cMap

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsSvgImport.BuildLabelMap", Err.Description, Erl

End Function


'--------------------------
' SVG reading
'--------------------------

'----------------------------------------------------------
'-- Purpose       : Checks that an SVG has the shape the import reads - one path per sector, its
'                   code in its id attribute, as mapshaper writes it with id-field= - and says
'                   what departs from it
'-- Prerequisites : none
'-- Invoked       : ufSvgImportWizard>CmdBtn_AddSvgs_Click
'-- Args          : sSvg    - the SVG text, whole
'                   sDetail - ByRef, out : the findings, localized, one per line ; "" when OK
'-- Returns       : peOBJ_SVGIMP_CHECK_OK ; _WARNED - importable, but part of the drawing will be
'                   lost or shifted, or some codes misread ; _REFUSED - no usable sector would come out
'-- N.B           : the thresholds let every mapshaper export pass clean and refuse the maps drawn in
'                   Inkscape, whose ids are mostly editor ids ("path" then digits), or a file without any
'                   id. A file with a warning is still listed
'-- N.B           : named groups are not counted : a path inside a group is imported all the same. Only
'                   the transforms that the import cannot apply are counted : an unreadable attribute
'                   (Me>ParseTransform), or a path that its matrix cannot carry (Me>TransformPath : an
'                   arc, H/V under a rotation)
'-- N.B           : the depth of a code is what the import reads in it : PROJECTSTRINGSPLITTER ("_")
'                   separates the levels, "FR_75" being a level-2 sector under "FR". All the codes of a
'                   mapshaper file share one depth, so an id that stands out, like "large_masses_of_water"
'                   on a wiki map, would be imported under parents that do not exist. A combo SVG holding
'                   several levels on purpose is warned too
'-- N.B           : the same tag walk as ImportSvgToMapSource, so the counts are those of the import
'----------------------------------------------------------
Public Function CheckSvgFormat(ByVal sSvg As String, ByRef sDetail As String) As peOBJ_SVGIMP_CHECKS

    On Error GoTo ErrH:

Dim sTag            As String, sID As String, sRawId As String
Dim sExamples       As String
Dim lPathStart      As Long, lTagEnd As Long
Dim lPaths          As Long, lWithId As Long
Dim lEditorIds      As Long, lOtherShapes As Long
Dim lUnreadable     As Long, lUntransformable As Long
Dim dctMatrices     As gpcDictionary
Dim sTransformed    As String
Dim lDepth          As Long, lMainDepth As Long, lMainCount As Long, lOtherDepths As Long
Dim dctIdDepths     As gpcDictionary, dctDepthCounts As gpcDictionary
Dim vShape          As Variant, vKey As Variant

    sDetail = vbNullString
    Set dctIdDepths = New gpcDictionary
    Set dctMatrices = PathMatrices(sSvg, lUnreadable)
    Set dctDepthCounts = New gpcDictionary

'---- the paths, and what their ids look like
    lPathStart = InStr(1, sSvg, "<path", vbBinaryCompare)
    Do While lPathStart > 0
        lTagEnd = InStr(lPathStart, sSvg, ">")
        If lTagEnd = 0 Then Exit Do
        sTag = Mid$(sSvg, lPathStart, lTagEnd - lPathStart + 1)
        lPaths = lPaths + 1
        sRawId = GetAttribute(sTag, "id")
        sID = LCase$(sRawId)
        If Len(sID) > 0 Then
            lWithId = lWithId + 1
            '-- an editor id : "path" then digits only, as Inkscape mints them
            If sID Like "path#*" Then
                If Not Mid$(sID, 5) Like "*[!0-9]*" Then lEditorIds = lEditorIds + 1
            End If
            '-- the depth the import will read, background sentinels (__OCEAN__ ...) aside
            If Left$(sRawId, Len(csSVGSENTINEL_PREFIX)) <> csSVGSENTINEL_PREFIX And Not dctIdDepths.Exists(sRawId) Then _
                dctIdDepths.Add sRawId, UBound(Split(sRawId, ThisWorkbook.PROJECTSTRINGSPLITTER)) + 1
        End If
        '-- the same test as the import : a path its matrix cannot ride stays where its numbers say
        If dctMatrices.Exists(lPathStart) Then
            If Not TransformPath(GetAttribute(sTag, "d"), dctMatrices(lPathStart), sTransformed) Then _
                lUntransformable = lUntransformable + 1
        End If
        lPathStart = InStr(lTagEnd + 1, sSvg, "<path", vbBinaryCompare)
    Loop

'---- what the import reads past : shapes other than paths
    For Each vShape In Array("<polygon", "<polyline", "<rect", "<circle", "<ellipse")
        lOtherShapes = lOtherShapes + CountOccurrences(sSvg, CStr(vShape))
    Next vShape

'---- the codes at another depth than the bulk of the file, with a few examples to find them by
    For Each vKey In dctIdDepths.Keys
        lDepth = dctIdDepths(vKey)
        If dctDepthCounts.Exists(lDepth) Then
            dctDepthCounts(lDepth) = dctDepthCounts(lDepth) + 1
        Else
            dctDepthCounts.Add lDepth, 1
        End If
    Next vKey
    For Each vKey In dctDepthCounts.Keys
        If dctDepthCounts(vKey) > lMainCount Then
            lMainCount = dctDepthCounts(vKey)
            lMainDepth = vKey
        End If
    Next vKey
    For Each vKey In dctIdDepths.Keys
        If dctIdDepths(vKey) <> lMainDepth Then
            lOtherDepths = lOtherDepths + 1
            If lOtherDepths <= clSVGCHECK_DEPTH_EXAMPLES Then _
                sExamples = sExamples & IIf(Len(sExamples) > 0, ", ", vbNullString) & CStr(vKey)
        End If
    Next vKey

'---- the verdict : no id, or ids that are not codes, refuse ; losses and misread codes only warn
    If lWithId = 0 Then
        CheckSvgFormat = peOBJ_SVGIMP_CHECK_REFUSED
    ElseIf lEditorIds * 100 >= lWithId * clSVGCHECK_EDITORIDS_PERCENT Then
        CheckSvgFormat = peOBJ_SVGIMP_CHECK_REFUSED
    ElseIf lPaths > lWithId Or lEditorIds > 0 Or lUnreadable > 0 Or lUntransformable > 0 Or _
           lOtherShapes > 0 Or lOtherDepths > 0 Then
        CheckSvgFormat = peOBJ_SVGIMP_CHECK_WARNED
    Else
        CheckSvgFormat = peOBJ_SVGIMP_CHECK_OK
        Exit Function
    End If

'---- the findings : the paths always, the rest when found
    sDetail = GetText("MBX_USRWARNG_MSG_TEXT_SVGCHKPATHS") & " " & lPaths & ", " & _
              GetText("MBX_USRWARNG_MSG_TEXT_SVGCHKWITHID") & " " & lWithId
    If lEditorIds > 0 Then _
        sDetail = sDetail & vbCrLf & GetText("MBX_USRWARNG_MSG_TEXT_SVGCHKEDITORIDS") & " " & lEditorIds
    If lUnreadable > 0 Then _
        sDetail = sDetail & vbCrLf & GetText("MBX_USRWARNG_MSG_TEXT_SVGCHKTRANSFORMS") & " " & lUnreadable
    If lUntransformable > 0 Then _
        sDetail = sDetail & vbCrLf & GetText("MBX_USRWARNG_MSG_TEXT_SVGCHKUNTRANSFORMABLE") & " " & lUntransformable
    If lOtherShapes > 0 Then _
        sDetail = sDetail & vbCrLf & GetText("MBX_USRWARNG_MSG_TEXT_SVGCHKOTHERSHAPES") & " " & lOtherShapes
    If lOtherDepths > 0 Then _
        sDetail = sDetail & vbCrLf & GetText("MBX_USRWARNG_MSG_TEXT_SVGCHKOTHERDEPTHS") & " " & lOtherDepths & _
                  " (" & sExamples & IIf(lOtherDepths > clSVGCHECK_DEPTH_EXAMPLES, ", ...", vbNullString) & ")"

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsSvgImport.CheckSvgFormat", Err.Description, Erl

End Function


'----------------------------------------------------------
'-- Purpose       : Counts the occurrences of a literal in a text
'-- Prerequisites : sWhat is not empty
'-- Invoked       : Me>CheckSvgFormat
'-- Args          : sText - the text ; sWhat - the literal, case-sensitive
'-- Returns       : the count
'-- N.B           : an InStr walk, not Len(Replace) : the text may weigh 34 MB, and Replace would
'                   copy it once per call
'----------------------------------------------------------
Private Function CountOccurrences(ByVal sText As String, ByVal sWhat As String) As Long

    On Error GoTo ErrH:

Dim lPos        As Long

    lPos = InStr(1, sText, sWhat, vbBinaryCompare)
    Do While lPos > 0
        CountOccurrences = CountOccurrences + 1
        lPos = InStr(lPos + Len(sWhat), sText, sWhat, vbBinaryCompare)
    Loop

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsSvgImport.CountOccurrences", Err.Description, Erl

End Function


'----------------------------------------------------------
'-- Purpose       : Reads one attribute value out of a start-tag string
'-- Prerequisites : none
'-- Invoked       : Me>ImportSvgToMapSource, >CheckSvgFormat, >PathMatrices
'-- Args          : sTag - the start tag ; sName - the attribute name
'-- Returns       : the attribute value, empty when absent
'-- N.B           : the leading space in the search key disambiguates d=" from the d="
'                   that sits inside id="
'----------------------------------------------------------
Private Function GetAttribute(ByVal sTag As String, ByVal sName As String) As String

    On Error GoTo ErrH:

Dim sKey    As String
Dim lStart  As Long, lEnd As Long

    sKey = " " & sName & "="""
    lStart = InStr(1, sTag, sKey, vbTextCompare)
    If lStart = 0 Then Exit Function

    lStart = lStart + Len(sKey)
    lEnd = InStr(lStart, sTag, """")
    If lEnd = 0 Then Exit Function

    GetAttribute = Mid$(sTag, lStart, lEnd - lStart)

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsSvgImport.GetAttribute", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Normalizes a path so that DrawFreeForm accepts it : a space around every
'                   command letter, commas turned into spaces, runs collapsed, trimmed
'-- Prerequisites : none
'-- Invoked       : Me>ImportSvgToMapSource, >TransformPath
'-- Args          : sPath - the raw path data
'-- Returns       : the normalized path
'-- N.B           : the spaces around command letters are what makes "600Z" or "200L"
'                   impossible - the parser reads tokens, not characters
'----------------------------------------------------------
Private Function NormalizePath(ByVal sPath As String) As String

    On Error GoTo ErrH:

Dim sCmd    As String
Dim i       As Long
Const csCMD_LETTERS As String = "MmLlHhVvCcSsQqTtAaZz"      'SVG commands, e/E excluded

    For i = 1 To Len(csCMD_LETTERS)
        sCmd = Mid$(csCMD_LETTERS, i, 1)
        sPath = Replace(sPath, sCmd, " " & sCmd & " ")
    Next i

    sPath = Replace(sPath, ",", " ")
    Do While InStr(sPath, "  ") > 0
        sPath = Replace(sPath, "  ", " ")
    Loop

    NormalizePath = Trim$(sPath)

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsSvgImport.NormalizePath", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Builds a frame rectangle path from the SVG viewBox
'-- Prerequisites : none
'-- Invoked       : Me>ImportSvgToMapSource
'-- Args          : sSvg - the whole SVG text
'-- Returns       : a closed rectangle path, empty when no viewBox was found
'----------------------------------------------------------
Private Function FrameRect(ByVal sSvg As String) As String

    On Error GoTo ErrH:

Dim asParts()   As String
Dim sViewBox    As String
Dim lStart      As Long, lEnd As Long

    lStart = InStr(1, sSvg, "viewBox=""", vbTextCompare)
    If lStart = 0 Then Exit Function
    lStart = lStart + Len("viewBox=""")

    lEnd = InStr(lStart, sSvg, """")
    If lEnd = 0 Then Exit Function
    sViewBox = Trim$(Mid$(sSvg, lStart, lEnd - lStart))

    sViewBox = Replace(sViewBox, ",", " ")
    Do While InStr(sViewBox, "  ") > 0: sViewBox = Replace(sViewBox, "  ", " "): Loop
    asParts = Split(sViewBox, " ")
    If UBound(asParts) < 3 Then Exit Function

    FrameRect = "M 0 0 L " & asParts(2) & " 0 L " & asParts(2) & " " & asParts(3) & _
                " L 0 " & asParts(3) & " Z"

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsSvgImport.FrameRect", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Reads the viewBox = "minX minY width height"
'-- Prerequisites : none
'-- Invoked       : Me>ComputeDrawnProjectedBounds
'-- Args          : sSvg - the whole SVG text ; the four out parameters
'-- Returns       : True when a usable viewBox was found (non-zero width and height)
'-- N.B           : Val is used on purpose - it always reads "." as the decimal separator,
'                   whatever the user's locale
'----------------------------------------------------------
Private Function SvgViewBox(ByVal sSvg As String, ByRef dblMinX As Double, ByRef dblMinY As Double, _
        ByRef dblW As Double, ByRef dblH As Double) As Boolean

    On Error GoTo ErrH:

Dim lStart      As Long, lEnd As Long
Dim sViewBox    As String
Dim asParts()   As String

    lStart = InStr(1, sSvg, "viewBox=""", vbTextCompare): If lStart = 0 Then Exit Function
    lStart = lStart + Len("viewBox=""")
    lEnd = InStr(lStart, sSvg, """"): If lEnd = 0 Then Exit Function
    sViewBox = Trim$(Mid$(sSvg, lStart, lEnd - lStart))

    sViewBox = Replace(sViewBox, ",", " ")
    Do While InStr(sViewBox, "  ") > 0: sViewBox = Replace(sViewBox, "  ", " "): Loop
    asParts = Split(sViewBox, " ")
    If UBound(asParts) < 3 Then Exit Function

    dblMinX = Val(asParts(0)): dblMinY = Val(asParts(1))
    dblW = Val(asParts(2)): dblH = Val(asParts(3))
    SvgViewBox = (dblW <> 0 And dblH <> 0)

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsSvgImport.SvgViewBox", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Bounding box of every drawn path, in SVG coordinates
'-- Prerequisites : polygons only, no curves or arcs - true of the mapshaper SVG output
'-- Invoked       : Me>ComputeDrawnProjectedBounds, >SvgLayerBounds
'-- Args          : sSvg - the whole SVG text ; the four out parameters
'-- Returns       : True when at least one coordinate was read
'-- N.B           : coordinates are read as x y pairs, command letters simply dropped.
'                   Binary compares throughout for performance
'-- N.B           : transforms are not applied here, unlike in the import : the prerequisite above -
'                   absolute polygons, as mapshaper writes them - already rules out the edited files
'                   that carry transforms, whose relative coordinates this reading would get wrong anyway
'----------------------------------------------------------
Private Function SvgContentBounds(ByVal sSvg As String, _
        ByRef dblXmin As Double, ByRef dblYMin As Double, _
        ByRef dblXmax As Double, ByRef dblYmax As Double) As Boolean

    On Error GoTo ErrH:

Dim lStart      As Long, lEnd As Long
Dim sPathData   As String
Dim asTok()     As String
Dim i           As Long
Dim dblValue    As Double
Dim bIsX        As Boolean, bAny As Boolean
Const cdblBIG   As Double = 1E+308

Dim ab()        As Byte
Dim lPos        As Long
Dim iCh         As Long

    dblXmin = cdblBIG: dblYMin = cdblBIG: dblXmax = -cdblBIG: dblYmax = -cdblBIG

    lStart = InStr(1, sSvg, " d=""", vbBinaryCompare) 'leading space : avoids id="
    Do While lStart > 0

        lStart = lStart + Len(" d=""")
        lEnd = InStr(lStart, sSvg, """"): If lEnd = 0 Then Exit Do
        sPathData = Mid$(sSvg, lStart, lEnd - lStart)

        '-- On byte pass instead of using Replace in strings
        '   N.B: VBA strings are UTF-16LE, so the ASCII code sits on the even byte
        ab = sPathData
        For lPos = 0 To UBound(ab) Step 2
            iCh = ab(lPos)
            If (iCh >= 65 And iCh <= 90) Or (iCh >= 97 And iCh <= 122) Or iCh = 44 Then ab(lPos) = 32
        Next lPos
        sPathData = ab
        asTok = Split(sPathData, " ")

        bIsX = True
        For i = 0 To UBound(asTok)
            If Len(asTok(i)) > 0 Then
                '-- first char is enough : letters and commas are already spaces, so a
                '   non-empty token is a number. Like "*#*" backtracks, and it ran millions
                '   of times here - roughly 200 tokens per path over 35 000 paths
                iCh = Asc(asTok(i))
                If (iCh >= 48 And iCh <= 57) Or iCh = 45 Or iCh = 43 Or iCh = 46 Then
                    dblValue = Val(asTok(i))
                    If bIsX Then
                        If dblValue < dblXmin Then dblXmin = dblValue
                        If dblValue > dblXmax Then dblXmax = dblValue
                    Else
                        If dblValue < dblYMin Then dblYMin = dblValue
                        If dblValue > dblYmax Then dblYmax = dblValue
                    End If
                    bIsX = Not bIsX: bAny = True
                End If
            End If
        Next i

        lStart = InStr(lEnd + 1, sSvg, " d=""", vbBinaryCompare)

    Loop

    SvgContentBounds = bAny

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsSvgImport.SvgContentBounds", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Bounding box of the paths of one layer of a mapshaper SVG, in SVG coordinates
'-- Prerequisites : the mapshaper SVG output : one flat <g id="..."> group per layer
'-- Invoked       : Me>ApplySvgGeoreferencing
'-- Args          : sSvg     - the whole SVG text
'                   sLayerID - the layer name, which mapshaper writes as the id of its group
'                   the four out parameters
'-- Returns       : True when the group exists and holds at least one coordinate
'----------------------------------------------------------
Private Function SvgLayerBounds(ByVal sSvg As String, ByVal sLayerID As String, _
        ByRef dblXmin As Double, ByRef dblYMin As Double, _
        ByRef dblXmax As Double, ByRef dblYmax As Double) As Boolean

    On Error GoTo ErrH:

Dim lStart  As Long, lEnd As Long

    lStart = InStr(1, sSvg, "<g id=""" & sLayerID & """", vbBinaryCompare)
    If lStart = 0 Then Exit Function
    lEnd = InStr(lStart, sSvg, "</g>", vbBinaryCompare)
    If lEnd = 0 Then Exit Function

    SvgLayerBounds = SvgContentBounds(Mid$(sSvg, lStart, lEnd - lStart), dblXmin, dblYMin, dblXmax, dblYmax)

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsSvgImport.SvgLayerBounds", Err.Description, Erl

End Function


'--------------------------
' SVG transforms
'--------------------------

'----------------------------------------------------------
'-- Purpose       : The net transform of every transformed path of an SVG : its own transform
'                   attribute composed with those of every element it sits in
'-- Prerequisites : none
'-- Invoked       : Me>ImportSvgToMapSource, >CheckSvgFormat
'-- Args          : sSvg        - the SVG text, whole
'                   lUnreadable - ByRef, out : the transform attributes ParseTransform could not read
'-- Returns       : tag position of the path ("<path" as InStr finds it) -> matrix, for the paths
'                   that move only ; empty when the file holds no transform at all
'-- N.B           : one pass over every tag, with a stack of matrices : an opening tag pushes its parent's
'                   matrix composed with its own, a closing tag pops, a self-closing tag pushes nothing.
'                   The key is the position at which the import's own walk finds the path. A file without
'                   "transform=" is not walked at all
'-- N.B           : an unreadable transform is ignored - its element moves as its parent does - and
'                   counted : CheckSvgFormat warns. The root viewBox is not a transform : the import reads
'                   viewBox coordinates
'----------------------------------------------------------
Private Function PathMatrices(ByVal sSvg As String, ByRef lUnreadable As Long) As gpcDictionary

    On Error GoTo ErrH:

Dim dctMatrices     As gpcDictionary
Dim cStack          As Collection
Dim vMatrix         As Variant, vOwn As Variant
Dim sTag            As String, sName As String, sTransform As String, sChar As String
Dim lPos            As Long, lEnd As Long, lNameEnd As Long

    Set dctMatrices = New gpcDictionary
    Set PathMatrices = dctMatrices
    lUnreadable = 0
    If InStr(1, sSvg, "transform=", vbBinaryCompare) = 0 Then Exit Function

    Set cStack = New Collection
    cStack.Add IdentityMatrix()

    lPos = InStr(1, sSvg, "<", vbBinaryCompare)
    Do While lPos > 0

        '-- the tags that hold no element : skipped whole
        If Mid$(sSvg, lPos, 4) = "<!--" Then
            lEnd = InStr(lPos, sSvg, "-->", vbBinaryCompare): If lEnd = 0 Then Exit Do
            lPos = InStr(lEnd + 3, sSvg, "<", vbBinaryCompare)
            GoTo NextTag
        End If
        If Mid$(sSvg, lPos, 9) = "<![CDATA[" Then
            lEnd = InStr(lPos, sSvg, "]]>", vbBinaryCompare): If lEnd = 0 Then Exit Do
            lPos = InStr(lEnd + 3, sSvg, "<", vbBinaryCompare)
            GoTo NextTag
        End If

        lEnd = InStr(lPos, sSvg, ">", vbBinaryCompare): If lEnd = 0 Then Exit Do
        sChar = Mid$(sSvg, lPos + 1, 1)

        If sChar = "!" Or sChar = "?" Then
            '-- a declaration or a processing instruction : no element
        ElseIf sChar = "/" Then
            '-- a closing tag : back to the parent's matrix. The root identity is never popped
            If cStack.Count > 1 Then cStack.Remove cStack.Count
        Else
            sTag = Mid$(sSvg, lPos, lEnd - lPos + 1)
            '-- the element name : up to the first blank, slash or ">"
            lNameEnd = 2
            Do While lNameEnd <= Len(sTag)
                sChar = Mid$(sTag, lNameEnd, 1)
                If sChar = " " Or sChar = vbTab Or sChar = vbCr Or sChar = vbLf Or sChar = "/" Or sChar = ">" Then Exit Do
                lNameEnd = lNameEnd + 1
            Loop
            sName = Mid$(sTag, 2, lNameEnd - 2)

            vMatrix = cStack(cStack.Count)
            sTransform = GetAttribute(sTag, "transform")
            If Len(sTransform) > 0 Then
                If ParseTransform(sTransform, vOwn) Then
                    vMatrix = ComposeMatrix(vMatrix, vOwn)
                Else
                    lUnreadable = lUnreadable + 1
                End If
            End If

            If sName = "path" Then
                If Not IsIdentityMatrix(vMatrix) Then dctMatrices.Add lPos, vMatrix
            End If
            If Mid$(sTag, Len(sTag) - 1, 1) <> "/" Then cStack.Add vMatrix
        End If

        lPos = InStr(lEnd + 1, sSvg, "<", vbBinaryCompare)
NextTag:
    Loop

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsSvgImport.PathMatrices", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Reads one SVG transform attribute - a list of matrix(), translate(), scale(),
'                   rotate(), skewX(), skewY() - as one matrix
'-- Prerequisites : none
'-- Invoked       : Me>PathMatrices
'-- Args          : sValue  - the attribute value
'                   vMatrix - ByRef, out : (a, b, c, d, e, f), x' = a x + c y + e, y' = b x + d y + f
'-- Returns       : False when a function is unknown or its arguments malformed : vMatrix is then
'                   not to be used
'-- N.B           : "A B" means B applied first, then A : the list composes left to right, each new
'                   step on the right of what came before
'-- N.B           : Val reads the numbers - a dot whatever the locale, exponents included
'----------------------------------------------------------
Private Function ParseTransform(ByVal sValue As String, ByRef vMatrix As Variant) As Boolean

    On Error GoTo ErrH:

Dim asArgs()    As String
Dim adArgs(0 To 5) As Double
Dim vStep       As Variant
Dim sName       As String, sArgs As String
Dim dblAngle    As Double
Dim lPos        As Long, lOpen As Long, lClose As Long, lCount As Long, i As Long

    vMatrix = IdentityMatrix()
    sValue = Replace(Replace(Replace(sValue, vbTab, " "), vbCr, " "), vbLf, " ")
    lPos = 1
    Do
        lOpen = InStr(lPos, sValue, "(", vbBinaryCompare)
        If lOpen = 0 Then Exit Do
        lClose = InStr(lOpen, sValue, ")", vbBinaryCompare)
        If lClose = 0 Then Exit Function

        sName = LCase$(Trim$(Replace(Mid$(sValue, lPos, lOpen - lPos), ",", " ")))
        sArgs = Trim$(Replace(Mid$(sValue, lOpen + 1, lClose - lOpen - 1), ",", " "))
        Do While InStr(sArgs, "  ") > 0: sArgs = Replace(sArgs, "  ", " "): Loop
        If Len(sArgs) = 0 Then Exit Function
        asArgs = Split(sArgs, " ")
        lCount = UBound(asArgs) + 1
        If lCount > 6 Then Exit Function
        Erase adArgs
        For i = 0 To lCount - 1
            adArgs(i) = Val(asArgs(i))
        Next i

        Select Case sName
            Case "matrix"
                If lCount <> 6 Then Exit Function
                vStep = Array(adArgs(0), adArgs(1), adArgs(2), adArgs(3), adArgs(4), adArgs(5))
            Case "translate"
                If lCount > 2 Then Exit Function
                vStep = Array(1#, 0#, 0#, 1#, adArgs(0), adArgs(1))
            Case "scale"
                If lCount > 2 Then Exit Function
                vStep = Array(adArgs(0), 0#, 0#, IIf(lCount = 2, adArgs(1), adArgs(0)), 0#, 0#)
            Case "rotate"
                If lCount <> 1 And lCount <> 3 Then Exit Function
                dblAngle = adArgs(0) * 4 * Atn(1) / 180
                vStep = Array(Cos(dblAngle), Sin(dblAngle), -Sin(dblAngle), Cos(dblAngle), 0#, 0#)
                '-- rotate(a, cx, cy) : around (cx, cy) rather than the origin
                If lCount = 3 Then _
                    vStep = ComposeMatrix(ComposeMatrix(Array(1#, 0#, 0#, 1#, adArgs(1), adArgs(2)), vStep), _
                                          Array(1#, 0#, 0#, 1#, -adArgs(1), -adArgs(2)))
            Case "skewx"
                If lCount <> 1 Then Exit Function
                vStep = Array(1#, 0#, Tan(adArgs(0) * 4 * Atn(1) / 180), 1#, 0#, 0#)
            Case "skewy"
                If lCount <> 1 Then Exit Function
                vStep = Array(1#, Tan(adArgs(0) * 4 * Atn(1) / 180), 0#, 1#, 0#, 0#)
            Case Else
                Exit Function
        End Select

        vMatrix = ComposeMatrix(vMatrix, vStep)
        lPos = lClose + 1
    Loop

    ParseTransform = True

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsSvgImport.ParseTransform", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Composes two matrices : the result applies vRight first, then vLeft
'-- Prerequisites : both are (a, b, c, d, e, f) arrays
'-- Invoked       : Me>PathMatrices, >ParseTransform
'-- Args          : vLeft, vRight - the two matrices
'-- Returns       : vLeft x vRight
'----------------------------------------------------------
Private Function ComposeMatrix(ByVal vLeft As Variant, ByVal vRight As Variant) As Variant

    On Error GoTo ErrH:

    ComposeMatrix = Array(vLeft(0) * vRight(0) + vLeft(2) * vRight(1), _
                          vLeft(1) * vRight(0) + vLeft(3) * vRight(1), _
                          vLeft(0) * vRight(2) + vLeft(2) * vRight(3), _
                          vLeft(1) * vRight(2) + vLeft(3) * vRight(3), _
                          vLeft(0) * vRight(4) + vLeft(2) * vRight(5) + vLeft(4), _
                          vLeft(1) * vRight(4) + vLeft(3) * vRight(5) + vLeft(5))

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsSvgImport.ComposeMatrix", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : The identity matrix
'-- Prerequisites : none
'-- Invoked       : Me>PathMatrices, >ParseTransform
'-- Returns       : (1, 0, 0, 1, 0, 0)
'----------------------------------------------------------
Private Function IdentityMatrix() As Variant
    IdentityMatrix = Array(1#, 0#, 0#, 1#, 0#, 0#)
End Function

'----------------------------------------------------------
'-- Purpose       : True when a matrix moves nothing
'-- Prerequisites : an (a, b, c, d, e, f) array
'-- Invoked       : Me>PathMatrices
'-- Args          : vMatrix - the matrix
'-- Returns       : Boolean
'-- N.B           : exact compares : a composed scale of 0.06543739 x 15.281783 is not the identity,
'                   and its 1E-05 residue is applied like any other - the result is right either way
'----------------------------------------------------------
Private Function IsIdentityMatrix(ByVal vMatrix As Variant) As Boolean
    IsIdentityMatrix = (vMatrix(0) = 1 And vMatrix(1) = 0 And vMatrix(2) = 0 And _
                        vMatrix(3) = 1 And vMatrix(4) = 0 And vMatrix(5) = 0)
End Function

'----------------------------------------------------------
'-- Purpose       : Applies a matrix to a path : the path as it is drawn, numbers rewritten
'-- Prerequisites : none
'-- Invoked       : Me>ImportSvgToMapSource, >CheckSvgFormat
'-- Args          : sPath   - the d attribute
'                   vMatrix - the net matrix (Me>PathMatrices)
'                   sOut    - ByRef, out : the transformed path, normalized ; "" when False
'-- Returns       : False when the path cannot ride the matrix - an arc (A/a), or H/V under a
'                   rotation or a skew - or is malformed : the caller then keeps it as written
'-- N.B           : no current point is needed : an absolute pair takes the whole matrix, a relative
'                   pair - a displacement - its linear part only. The first pair of a path opening on "m" is
'                   absolute, as SVG reads it
'-- N.B           : H/V keep their letter while the matrix only scales and moves ; a rotation would turn
'                   them into L, which needs the current point, so they are refused
'-- N.B           : tokens map one to one, so the output is built in an array the size of the input
'----------------------------------------------------------
Private Function TransformPath(ByVal sPath As String, ByVal vMatrix As Variant, ByRef sOut As String) As Boolean

    On Error GoTo ErrH:

Dim asTokens()  As String, asOut() As String
Dim sToken      As String, sCommand As String
Dim dblValue    As Double, dblX As Double
Dim lCommands   As Long, lPairs As Long, i As Long
Dim bPending    As Boolean, bRotates As Boolean, bAbsolute As Boolean

    sOut = vbNullString
    If Len(Trim$(sPath)) = 0 Then Exit Function             'nothing to carry : kept as written
    bRotates = (vMatrix(1) <> 0 Or vMatrix(2) <> 0)
    asTokens = Split(NormalizePath(sPath), " ")
    ReDim asOut(0 To UBound(asTokens))

    For i = 0 To UBound(asTokens)
        sToken = asTokens(i)

        If Len(sToken) = 1 And sToken Like "[A-Za-z]" Then
            '-- a command letter : e/E never stand alone, NormalizePath leaves them in their number
            If bPending Then Exit Function
            Select Case sToken
                Case "A", "a": Exit Function
                Case "H", "h", "V", "v": If bRotates Then Exit Function
            End Select
            sCommand = sToken
            lCommands = lCommands + 1
            lPairs = 0
            asOut(i) = sToken

        Else
            If Len(sCommand) = 0 Then Exit Function         'a number before any command
            dblValue = Val(sToken)
            Select Case sCommand
                Case "H": asOut(i) = DotNumber(vMatrix(0) * dblValue + vMatrix(4))
                Case "h": asOut(i) = DotNumber(vMatrix(0) * dblValue)
                Case "V": asOut(i) = DotNumber(vMatrix(3) * dblValue + vMatrix(5))
                Case "v": asOut(i) = DotNumber(vMatrix(3) * dblValue)
                Case "Z", "z": Exit Function                    'z takes no number
                Case Else
                    '-- every other command is a run of x y pairs : x waits for its y
                    If Not bPending Then
                        dblX = dblValue
                        bPending = True
                    Else
                        bAbsolute = (StrComp(sCommand, UCase$(sCommand), vbBinaryCompare) = 0) Or _
                                    (sCommand = "m" And lCommands = 1 And lPairs = 0)
                        If bAbsolute Then
                            asOut(i - 1) = DotNumber(vMatrix(0) * dblX + vMatrix(2) * dblValue + vMatrix(4))
                            asOut(i) = DotNumber(vMatrix(1) * dblX + vMatrix(3) * dblValue + vMatrix(5))
                        Else
                            asOut(i - 1) = DotNumber(vMatrix(0) * dblX + vMatrix(2) * dblValue)
                            asOut(i) = DotNumber(vMatrix(1) * dblX + vMatrix(3) * dblValue)
                        End If
                        bPending = False
                        lPairs = lPairs + 1
                    End If
            End Select
        End If
    Next i

    If bPending Then Exit Function                          'an x without its y

    sOut = Join(asOut, " ")
    TransformPath = True

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsSvgImport.TransformPath", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Writes a number with a dot for decimal separator, whatever the locale
'-- Prerequisites : none
'-- Invoked       : Me>TransformPath
'-- Args          : dblValue - the number
'-- Returns       : the number, rounded to ciSVGTRANSFORM_DECIMALS decimals
'-- N.B           : Str$, not CStr : CStr writes "549,7" on a French machine, which the drawer's Val
'                   reads as 549 - the path is destroyed without an error. Same idiom as the mx-drawn-*
'                   annotations of ComputeDrawnProjectedBounds, two quirks of Str$ mended below : the
'                   leading zero it drops, and the "-0" of a value rounded to zero. An exponent
'                   ("1E-04") is kept : it starts with a digit, and Val reads it
'----------------------------------------------------------
Private Function DotNumber(ByVal dblValue As Double) As String

Dim dblRounded  As Double
Dim sNumber     As String

    dblRounded = Round(dblValue, ciSVGTRANSFORM_DECIMALS)
    '-- a value rounded to zero from below would come out "-0" : written "0"
    If dblRounded = 0 Then
        DotNumber = "0"
        Exit Function
    End If

    sNumber = Trim$(Str$(dblRounded))
    '-- Str$ drops the leading zero (".5", "-.5"), and the drawer tells a number from a letter by its
    '   first character - a digit or "-" (mxMapShapesDrawer, the "m" chunk joint) : the zero is put back
    If Left$(sNumber, 1) = "." Then
        sNumber = "0" & sNumber
    ElseIf Left$(sNumber, 2) = "-." Then
        sNumber = "-0" & Mid$(sNumber, 2)
    End If
    DotNumber = sNumber

End Function


'--------------------------
' File readers
'--------------------------

'----------------------------------------------------------
'-- Purpose       : Reads a mapshaper labels CSV as a 2D array, UTF-8, cross-platform
'-- Prerequisites : four fields per line, in this order : code, reference point, bbox, name
'-- Invoked       : Me>ImportSvgInteractive ; xdevMapshaper>BuildSourceFromGeoJson
'-- Args          : sPath - full path of the CSV
'-- Returns       : a 1-based (n, 4) array : code | name | reference point | bbox ; Empty when
'                   the file holds no usable line
'-- N.B           : the separator inside reference point and bbox is ";" precisely because "," is
'                   the CSV separator ; the name comes last because it is the only field
'                   that may be quoted
'----------------------------------------------------------
Public Function ReadLabelsCsvUtf8(ByVal sPath As String, _
                                  Optional ByVal bWithGroup As Boolean = False) As Variant
                                  
    On Error GoTo ErrH:

Dim cLines      As Collection
Dim avTmp()     As Variant
Dim asLines()   As String
Dim vLine       As Variant
Dim sAll        As String
Dim sCode       As String, sName As String
Dim sLonLatRefPoint   As String, sBbox As String, sRest As String
Dim i           As Long, lSep As Long

    sAll = ReadFileUtf8(sPath)
    If Len(sAll) = 0 Then Exit Function

    asLines = Split(Replace(sAll, vbCr, vbNullString), vbLf)
    Set cLines = New Collection

    For i = LBound(asLines) To UBound(asLines)

        lSep = InStr(asLines(i), ","): If lSep = 0 Then GoTo NextLine
        sCode = Trim$(Left$(asLines(i), lSep - 1))
        sRest = Mid$(asLines(i), lSep + 1)

        lSep = InStr(sRest, ","): If lSep = 0 Then GoTo NextLine
        sLonLatRefPoint = Left$(sRest, lSep - 1): sRest = Mid$(sRest, lSep + 1)        'reference point "cx;cy"

        Dim sGroup As String
        sGroup = vbNullString
        lSep = InStr(sRest, ",")
        If lSep = 0 Then
            sBbox = sRest: sName = vbNullString
        Else
            sBbox = Left$(sRest, lSep - 1): sName = Mid$(sRest, lSep + 1)        'bbox "W;S;E;N", name = the rest
        End If
        '-- group column sits between bbox and name (the -filter-fields order), so the
        '   name keeps its "rest of the line" quote handling. No comma in group values.
        If bWithGroup And Len(sName) > 0 Then
            lSep = InStr(sName, ",")
            If lSep = 0 Then
                sGroup = sName: sName = vbNullString
            Else
                sGroup = Left$(sName, lSep - 1): sName = Mid$(sName, lSep + 1)
            End If
        End If

        '-- Unquotes the name and collapses the doubled quotes
        If Len(sName) >= 2 Then
            If Left$(sName, 1) = """" And Right$(sName, 1) = """" Then _
                sName = Replace(Mid$(sName, 2, Len(sName) - 2), """""", """")
        End If

         If Len(sCode) > 0 Then cLines.Add Array(sCode, sName, sLonLatRefPoint, sBbox, sGroup)

NextLine:
    Next i

    If cLines.Count = 0 Then Exit Function

    ReDim avTmp(1 To cLines.Count, 1 To 5)

    i = 0
    For Each vLine In cLines
        i = i + 1
        avTmp(i, 1) = vLine(0)
        avTmp(i, 2) = vLine(1)
        avTmp(i, 3) = vLine(2)
        avTmp(i, 4) = vLine(3)
        avTmp(i, 5) = vLine(4)
    Next vLine

    ReadLabelsCsvUtf8 = avTmp

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsSvgImport.ReadLabelsCsvUtf8", Err.Description, Erl

End Function


'--------------------------
' Mapshaper "-info" parsers
'--------------------------

'----------------------------------------------------------
'-- Purpose       : Extracts the four WGS84 bounds (West, South, East, North) from a pasted
'                   mapshaper "-info" block
'-- Prerequisites : none - pure, holds no state
'-- Invoked       : Me>ApplySvgGeoreferencing ; ufSourceGeoreferencing>EvaluateInfo
'-- Args          : sInfo - the "-info" text ; the four out parameters
'-- Returns       : True and the arguments filled when at least four numbers were found,
'                   read after the "Bounds" keyword when it is present
'-- N.B           : the scan is character-based and uses Val, because IsNumeric is
'                   locale-sensitive and rejects "364.44" under a French locale
'----------------------------------------------------------
Public Function ParseMapshaperBounds(ByVal sInfo As String, _
        ByRef dblWest As Double, ByRef dblSouth As Double, _
        ByRef dblEast As Double, ByRef dblNorth As Double) As Boolean

    On Error GoTo ErrH:

Dim sTail       As String, sTok As String, sChar As String
Dim lPos        As Long, i As Long, n As Long
Dim adbValues(1 To 4) As Double
Dim bInNumber   As Boolean

    lPos = InStr(1, sInfo, "Bounds", vbTextCompare)                 'anchors on the keyword when present
    If lPos > 0 Then sTail = Mid$(sInfo, lPos + 6) Else sTail = sInfo

    For i = 1 To Len(sTail)                                         'first four numbers, sign and "." decimal
        sChar = Mid$(sTail, i, 1)
        If sChar Like "[0-9]" Or sChar = "-" Or sChar = "." Then
            sTok = sTok & sChar: bInNumber = True
        ElseIf bInNumber Then
            If sTok Like "*#*" Then n = n + 1: adbValues(n) = Val(sTok)      'ignores a lone "-"
            sTok = vbNullString: bInNumber = False
            If n = 4 Then Exit For
        End If
    Next i
    If bInNumber And n < 4 And sTok Like "*#*" Then n = n + 1: adbValues(n) = Val(sTok)

    If n < 4 Then Exit Function

    dblWest = adbValues(1): dblSouth = adbValues(2)                 'mapshaper order : xmin ymin xmax ymax
    dblEast = adbValues(3): dblNorth = adbValues(4)
    ParseMapshaperBounds = True

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsSvgImport.ParseMapshaperBounds", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Projection parameters read from the non-longlat "+proj=" block of a
'                   mapshaper "-info"
'-- Prerequisites : none
'-- Invoked       : mxGeoCodedShapes>DrawGCShape
'-- Args          : sInfo - the "-info" text ; the five out parameters
'-- Returns       : True when a projected proj4 string was found, so the arguments are
'                   filled ; False otherwise, and the caller falls back on its presets
'----------------------------------------------------------
Public Function ParseMapshaperProjParams(ByVal sInfo As String, _
        ByRef dblLon0 As Double, ByRef dblLat0 As Double, _
        ByRef dblLat1 As Double, ByRef dblLat2 As Double, ByRef dblEcc2 As Double) As Boolean

    On Error GoTo ErrH:

Dim lPos    As Long
Dim sTail   As String

    lPos = 1
    Do                                                              'finds a +proj= that is not longlat
        lPos = InStr(lPos, sInfo, "+proj=", vbTextCompare)
        If lPos = 0 Then Exit Function
        If InStr(lPos, sInfo, "+proj=longlat", vbTextCompare) <> lPos Then Exit Do
        lPos = lPos + 6
    Loop

    sTail = Mid$(sInfo, lPos)
    dblLon0 = Proj4Num(sTail, "+lon_0="): dblLat0 = Proj4Num(sTail, "+lat_0=")
    dblLat1 = Proj4Num(sTail, "+lat_1="): dblLat2 = Proj4Num(sTail, "+lat_2=")
    dblEcc2 = IIf(InStr(1, sTail, "sphere", vbTextCompare) > 0, 0, 0.0066943800229)      'GRS80 / WGS84 by default
    ParseMapshaperProjParams = True

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsSvgImport.ParseMapshaperProjParams", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Bounds of the projected geometry, in metres, plus the false origin,
'                   read from the second "-info" block (the one after -proj)
'-- Prerequisites : none
'-- Invoked       : Me>ComputeDrawnProjectedBounds ; mxGeoCodedShapes>DrawGCShape
'-- Args          : sInfo - the "-info" text ; the six out parameters
'-- Returns       : True when a projected block exists ; False for an unprojected source,
'                   where the caller keeps its lon/lat grid sampling, exact there
'-- N.B           : the "mx-drawn-extent:" annotation written at import time wins over the
'                   second "Bounds". Simplification shaves extremes off the drawn paths -
'                   Ouessant, the cape of Corsica - which the -info still carries, so
'                   calibrating on the -info alone shifts every geocoded object
'----------------------------------------------------------
Public Function ParseMapshaperProjectedBounds(ByVal sInfo As String, _
        ByRef dblXmin As Double, ByRef dblYMin As Double, _
        ByRef dblXmax As Double, ByRef dblYmax As Double, _
        ByRef dblX0 As Double, ByRef dblY0 As Double) As Boolean

    On Error GoTo ErrH:

Dim lProj       As Long, lPos As Long, lBounds1 As Long, lBounds2 As Long, lDrawn As Long
Dim sTail       As String, sTok As String, sChar As String
Dim i           As Long, n As Long
Dim adbValues(1 To 4) As Double
Dim bInNumber   As Boolean

'---- Requires a projected +proj= (not longlat) ; an unprojected source returns False
    lPos = 1
    Do
        lProj = InStr(lPos, sInfo, "+proj=", vbTextCompare)
        If lProj = 0 Then Exit Function
        If InStr(lProj, sInfo, "+proj=longlat", vbTextCompare) <> lProj Then Exit Do
        lPos = lProj + 6
    Loop

    dblX0 = Proj4Num(Mid$(sInfo, lProj), "+x_0=")                   '0 when absent (custom proj, no EPSG)
    dblY0 = Proj4Num(Mid$(sInfo, lProj), "+y_0=")

'---- Extent of what is actually drawn when it was annotated at import, second "Bounds" otherwise
    lDrawn = InStr(1, sInfo, "mx-drawn-extent:", vbTextCompare)
    If lDrawn > 0 Then
        sTail = Mid$(sInfo, lDrawn + Len("mx-drawn-extent:"))
    Else
        lBounds1 = InStr(1, sInfo, "Bounds", vbTextCompare)
        If lBounds1 = 0 Then Exit Function
        lBounds2 = InStr(lBounds1 + 6, sInfo, "Bounds", vbTextCompare)
        If lBounds2 = 0 Then Exit Function
        sTail = Mid$(sInfo, lBounds2 + 6)
    End If

    For i = 1 To Len(sTail)                                         'first four numbers, sign and "." decimal
        sChar = Mid$(sTail, i, 1)
        If sChar Like "[0-9]" Or sChar = "-" Or sChar = "." Then
            sTok = sTok & sChar: bInNumber = True
        ElseIf bInNumber Then
            If sTok Like "*#*" Then n = n + 1: adbValues(n) = Val(sTok)
            sTok = vbNullString: bInNumber = False
            If n = 4 Then Exit For
        End If
    Next i
    If bInNumber And n < 4 And sTok Like "*#*" Then n = n + 1: adbValues(n) = Val(sTok)

    If n < 4 Then Exit Function

    dblXmin = adbValues(1): dblYMin = adbValues(2)                  'mapshaper order : xmin ymin xmax ymax
    dblXmax = adbValues(3): dblYmax = adbValues(4)
    ParseMapshaperProjectedBounds = True

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsSvgImport.ParseMapshaperProjectedBounds", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : The first four numbers of a text, mapshaper's "xmin ymin xmax ymax" order
'-- Prerequisites : adbOut dimensioned 1 To 4
'-- Invoked       : Me>ParseMapshaperLayerBounds
'-- Args          : sTail - the text to scan ; adbOut - out, the four values
'-- Returns       : True when four numbers were found
'-- N.B           : sign and "." decimal only : mapshaper writes invariant numbers, and Val is
'                   locale-proof where CDbl would read a French comma
'-- N.B           : ParseMapshaperProjectedBounds still carries its own copy of this scan - it is
'                   on the geocoding path and was left untouched on purpose. To be unified once
'                   this lot is recetted
'----------------------------------------------------------
Private Function FirstFourNumbers(ByVal sTail As String, ByRef adbOut() As Double) As Boolean

    On Error GoTo ErrH:

Dim sTok    As String, sChar As String
Dim i       As Long, n As Long
Dim bIn     As Boolean

    For i = 1 To Len(sTail)
        sChar = Mid$(sTail, i, 1)
        If sChar Like "[0-9]" Or sChar = "-" Or sChar = "." Then
            sTok = sTok & sChar: bIn = True
        ElseIf bIn Then
            If sTok Like "*#*" Then n = n + 1: adbOut(n) = Val(sTok)
            sTok = vbNullString: bIn = False
            If n = 4 Then Exit For
        End If
    Next i
    If bIn And n < 4 And sTok Like "*#*" Then n = n + 1: adbOut(n) = Val(sTok)

    FirstFourNumbers = (n = 4)

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsSvgImport.FirstFourNumbers", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : The projected bounds of one named mapshaper layer, read from the -info dump
'-- Prerequisites : none
'-- Invoked       : Me>ApplySvgGeoreferencing
'-- Args          : sInfo - the whole -info text ; sLayerName - the layer to read ;
'                   dblXmin..dblYmax - out
'-- Returns       : True when that layer was found with usable bounds
'-- N.B           : matches on the layer name and takes its last block : mapshaper prints one
'                   -info per call, so the same layer appears before and after projection, and it
'                   is the projected one that matters. Its twin ParseMapshaperProjectedBounds
'                   counts blocks instead, which is why a third -info would have broken it -
'                   here nothing is counted
'----------------------------------------------------------
Public Function ParseMapshaperLayerBounds(ByVal sInfo As String, ByVal sLayerName As String, _
        ByRef dblXmin As Double, ByRef dblYMin As Double, _
        ByRef dblXmax As Double, ByRef dblYmax As Double) As Boolean

    On Error GoTo ErrH:

Dim adbValues(1 To 4)   As Double
Dim lPos                As Long, lLayer As Long, lFound As Long
Dim lEol                As Long, lBounds As Long
Dim sName               As String

    If Len(sInfo) = 0 Or Len(sLayerName) = 0 Then Exit Function

    lPos = 1
    Do
        lLayer = InStr(lPos, sInfo, "Layer:", vbTextCompare)
        If lLayer = 0 Then Exit Do
        lEol = InStr(lLayer, sInfo, vbLf)
        If lEol = 0 Then lEol = Len(sInfo) + 1
        sName = Trim$(Replace(Mid$(sInfo, lLayer + Len("Layer:"), _
                                    lEol - lLayer - Len("Layer:")), vbCr, vbNullString))
        If StrComp(sName, sLayerName, vbTextCompare) = 0 Then lFound = lLayer
        lPos = lLayer + Len("Layer:")
    Loop
    If lFound = 0 Then Exit Function

    lBounds = InStr(lFound, sInfo, "Bounds", vbTextCompare)
    If lBounds = 0 Then Exit Function
    If Not FirstFourNumbers(Mid$(sInfo, lBounds + Len("Bounds")), adbValues) Then Exit Function

    dblXmin = adbValues(1): dblYMin = adbValues(2)
    dblXmax = adbValues(3): dblYmax = adbValues(4)
    ParseMapshaperLayerBounds = True

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsSvgImport.ParseMapshaperLayerBounds", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Reads a four-number box annotated in a ProjectionInfo, e.g.
'                   "mx-drawn-svgbox: 1,1,799,689.18" or "mx-fragment-svgbox: 201|122|626|582"
'-- Prerequisites : none
'-- Invoked       : mxBackgroundShapes>DrawBackFrame ; mxGeoCodedShapes>DrawGCShape
'-- Args          : sInfo - the ProjectionInfo text ; sKey - the annotation key, colon included ;
'                   the four out parameters
'-- Returns       : True when the key was found and four numbers could be read
'-- N.B           : separator-agnostic (comma or "|") - it scans the first four numbers after
'                   the key, same technique as ParseMapshaperProjectedBounds. Reading stops at
'                   the end of the line so the next annotation cannot bleed in
'----------------------------------------------------------
Public Function ParseAnnotatedBox(ByVal sInfo As String, ByVal sKey As String, _
        ByRef dblX1 As Double, ByRef dblY1 As Double, _
        ByRef dblX2 As Double, ByRef dblY2 As Double) As Boolean

    On Error GoTo ErrH:

Dim lPos        As Long, lEol As Long, i As Long, n As Long
Dim sTail       As String, sTok As String, sChar As String
Dim adbValues(1 To 4) As Double
Dim bInNumber   As Boolean

    lPos = InStr(1, sInfo, sKey, vbTextCompare)
    If lPos = 0 Then Exit Function
    sTail = Mid$(sInfo, lPos + Len(sKey))

    lEol = InStr(sTail, vbLf)
    If lEol = 0 Then lEol = InStr(sTail, vbCr)
    If lEol > 0 Then sTail = Left$(sTail, lEol - 1)

    For i = 1 To Len(sTail)
        sChar = Mid$(sTail, i, 1)
        If sChar Like "[0-9]" Or sChar = "-" Or sChar = "." Then
            sTok = sTok & sChar: bInNumber = True
        ElseIf bInNumber Then
            If sTok Like "*#*" Then n = n + 1: adbValues(n) = Val(sTok)
            sTok = vbNullString: bInNumber = False
            If n = 4 Then Exit For
        End If
    Next i
    If bInNumber And n < 4 And sTok Like "*#*" Then n = n + 1: adbValues(n) = Val(sTok)

    If n < 4 Then Exit Function

    dblX1 = adbValues(1): dblY1 = adbValues(2)
    dblX2 = adbValues(3): dblY2 = adbValues(4)
    ParseAnnotatedBox = True

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsSvgImport.ParseAnnotatedBox", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Projected bounds of what is actually drawn : the bbox of the rendered
'                   SVG paths, reprojected through the viewBox / -info correspondence
'-- Prerequisites : none
'-- Invoked       : Me>ApplySvgGeoreferencing ; ufSourceGeoreferencing>EvaluateInfo
'-- Args          : sSvg, sInfo - the SVG text and the "-info" text ; the four out parameters
'                   dblSvgX1..Y2 - [out] the SVG content box the bounds are the image of
'-- Returns       : True when both the viewBox and a projected block were readable
'-- N.B           : the correspondence is affine and computed axis by axis, so it survives a
'                   non-uniform SVG. This is what makes the calibration robust when
'                   simplification drops an extreme point from the drawing
'----------------------------------------------------------
Public Function ComputeDrawnProjectedBounds(ByVal sSvg As String, ByVal sInfo As String, _
        ByRef dblDXmin As Double, ByRef dblDYmin As Double, _
        ByRef dblDXmax As Double, ByRef dblDYmax As Double, _
        Optional ByRef dblSvgX1 As Double, Optional ByRef dblSvgY1 As Double, _
        Optional ByRef dblSvgX2 As Double, Optional ByRef dblSvgY2 As Double) As Boolean
        
    On Error GoTo ErrH:

Dim dblVbMinX   As Double, dblVbMinY As Double, dblVbW As Double, dblVbH As Double
Dim dblSx1      As Double, dblSy1 As Double, dblSx2 As Double, dblSy2 As Double
Dim dblPXmin    As Double, dblPYmin As Double, dblPXmax As Double, dblPYmax As Double
Dim dblX0       As Double, dblY0 As Double

    If Not SvgViewBox(sSvg, dblVbMinX, dblVbMinY, dblVbW, dblVbH) Then Exit Function
    If Not SvgContentBounds(sSvg, dblSx1, dblSy1, dblSx2, dblSy2) Then Exit Function
    If Not ParseMapshaperProjectedBounds(sInfo, dblPXmin, dblPYmin, dblPXmax, dblPYmax, dblX0, dblY0) Then Exit Function

    dblDXmin = dblPXmin + ((dblSx1 - dblVbMinX) / dblVbW) * (dblPXmax - dblPXmin)
    dblDXmax = dblPXmin + ((dblSx2 - dblVbMinX) / dblVbW) * (dblPXmax - dblPXmin)
    dblDYmax = dblPYmax - ((dblSy1 - dblVbMinY) / dblVbH) * (dblPYmax - dblPYmin)    'top of the SVG is North
    dblDYmin = dblPYmax - ((dblSy2 - dblVbMinY) / dblVbH) * (dblPYmax - dblPYmin)    'bottom of the SVG is South

'---- The SVG content box that the four bounds above are the image of : together they define
'     the affine SVG <-> projected correspondence, which a partial drawing needs to calibrate
'     on itself (the map is drawn 1:1 in the SVG frame, so a fragment sits at its own place)
    dblSvgX1 = dblSx1: dblSvgY1 = dblSy1
    dblSvgX2 = dblSx2: dblSvgY2 = dblSy2

    ComputeDrawnProjectedBounds = True
    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsSvgImport.ComputeDrawnProjectedBounds", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Extracts the projected proj4 string, rebuilt on a single line
'-- Prerequisites : none
'-- Invoked       : Me>ApplySvgGeoreferencing
'-- Args          : sInfo - the "-info" text
'-- Returns       : the proj4 string, empty when no "+proj=" was found
'-- N.B           : takes the last "+proj=" of the text : the block that follows -proj or, for a source
'                   never reprojected, the "+proj=longlat" of the first block. Line breaks are collapsed
'                   first, PowerShell may cut a "+key=value" token in two
'----------------------------------------------------------
Public Function ExtractProjectedProj4(ByVal sInfo As String) As String

    On Error GoTo ErrH:

Dim lPos    As Long, lNext As Long, i As Long
Dim sTail   As String, sTok As String, sOut As String
Dim vTok    As Variant

    lNext = InStr(1, sInfo, "+proj=", vbTextCompare)
    Do While lNext > 0
        lPos = lNext
        lNext = InStr(lNext + 6, sInfo, "+proj=", vbTextCompare)
    Loop
    If lPos = 0 Then Exit Function

    sTail = Mid$(sInfo, lPos)
    sTail = Replace(Replace(sTail, vbCr, " "), vbLf, " ")           'glues the cut lines back together
    vTok = Split(sTail, " ")

    For i = LBound(vTok) To UBound(vTok)
        sTok = vTok(i)
        If Left$(sTok, 1) = "+" Then
            sOut = sOut & IIf(Len(sOut) > 0, " ", vbNullString) & sTok
        ElseIf Len(sTok) > 0 And Len(sOut) > 0 Then
            Exit For                                                'first non-proj4 token ends the string
        End If
    Next i

    ExtractProjectedProj4 = sOut

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsSvgImport.ExtractProjectedProj4", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Georeferences a map source out of its drawn SVG and of the mapshaper "-info"
'                   dump that produced it : the compact ProjectionInfo (projected proj4 + the
'                   mx-drawn-* annotations, + mx-limb-extent when measurable), the projection code
'                   and label, the back-frame geometry and - when the dump holds WGS84 bounds -
'                   the geocoding settings
'-- Prerequisites : mxSrcSht resolves the sheet being authored
'-- Invoked       : Me>ImportSvgInteractive ; xdevMapshaper>BuildSourceFromGeoJson
'-- Args          : mxSrcSht      - the source to georeference
'                   sSvgText      - the SVG text of the drawing the -info describes
'                   sInfo         - the whole "-info" text, both blocks (before and after -proj)
'                   sDrawnSvgText - optional : the SVG the shapes are built from, when it is not sSvgText
'                   sDrawnLayerID - the id of the land layer in sDrawnSvgText ; required with it
'-- Returns       : False, writing nothing, when the drawn extent cannot be computed : the caller
'                   raises in its own words, since a scripted run and a wizard do not give the
'                   same remedy. True once every setting is written
'-- N.B           : one procedure for both authoring paths : a raw -info would give a source without any
'                   mx-drawn-* annotation, hence without the SVG calibration of the geocoding.
'                   ParseMapshaperProjectedBounds refuses +proj=longlat by contract : a plate carree is
'                   exported with +proj=eqc
'-- N.B           : the limb is optional : a dump may have no "mxlimb" layer, and a whole-globe rectangle
'                   in a regional or divergent projection still yields a number, so a limb wider than
'                   dblLIMBMAXRATIO times the drawn extent is dropped
'-- N.B           : a combined export (decor, ocean) fits its frame to every layer, so the land fills
'                   only part of it. mx-drawn-svgbox is then the land layer's box in sDrawnSvgText : it
'                   must be read in the frame the shapes are built in, never in the land-only SVG
'----------------------------------------------------------
Public Function ApplySvgGeoreferencing( _
        ByVal mxSrcSht As mxMapSourceSheet, _
        ByVal sSvgText As String, _
        ByVal sInfo As String, _
        Optional ByVal sDrawnSvgText As String = vbNullString, _
        Optional ByVal sDrawnLayerID As String = vbNullString) As Boolean
        
    On Error GoTo ErrH:

Const dblLIMBMAXRATIO   As Double = 2#
Dim sProjectionInfo     As String, sProj4 As String
Dim dDXmn As Double, dDYmn As Double, dDXmx As Double, dDYmx As Double
Dim dSx1 As Double, dSy1 As Double, dSx2 As Double, dSy2 As Double
Dim dLxmn As Double, dLymn As Double, dLxmx As Double, dLymx As Double
Dim dW As Double, dS As Double, dE As Double, dN As Double
Dim eProjCode           As peOBJ_MAPSRC_PJNTYPES

    If Not Me.ComputeDrawnProjectedBounds(sSvgText, sInfo, dDXmn, dDYmn, dDXmx, dDYmx, _
                                          dSx1, dSy1, dSx2, dSy2) Then Exit Function

'---- The SVG box in the frame of the SVG the shapes are built from (see N.B.)
    If Len(sDrawnSvgText) > 0 Then
        If Not SvgLayerBounds(sDrawnSvgText, sDrawnLayerID, dSx1, dSy1, dSx2, dSy2) Then _
            Err.Raise peERR_ERRHDL_CODENBR_GEOREFERENCINGFAILED, "mxMapsSvgImport.ApplySvgGeoreferencing", _
                "The drawn SVG holds no layer '" & sDrawnLayerID & "' : its frame cannot be calibrated."
    End If

'---- Compact ProjectionInfo : the projected proj4 and the drawn extent. The rest of the -info
'     (attribute dumps, WGS84 block, paths) is useless to the drawing ; the WGS84 bounds go to
'     the geocoding settings below. Str$ + Trim$ = "." decimal, whatever the locale
    sProj4 = Me.ExtractProjectedProj4(sInfo)
    sProjectionInfo = sProj4 & vbCrLf & "mx-drawn-extent: " & _
        Trim$(Str$(dDXmn)) & "," & Trim$(Str$(dDYmn)) & "," & _
        Trim$(Str$(dDXmx)) & "," & Trim$(Str$(dDYmx)) & vbCrLf & "mx-drawn-svgbox: " & _
        Trim$(Str$(dSx1)) & "," & Trim$(Str$(dSy1)) & "," & _
        Trim$(Str$(dSx2)) & "," & Trim$(Str$(dSy2))

'---- The limb, when mapshaper measured one the source actually covers (see N.B.)
    If Me.ParseMapshaperLayerBounds(sInfo, "mxlimb", dLxmn, dLymn, dLxmx, dLymx) Then
        If (dDXmx - dDXmn) > 0 And (dDYmx - dDYmn) > 0 _
           And (dLxmx - dLxmn) <= dblLIMBMAXRATIO * (dDXmx - dDXmn) _
           And (dLymx - dLymn) <= dblLIMBMAXRATIO * (dDYmx - dDYmn) Then
            sProjectionInfo = sProjectionInfo & vbCrLf & "mx-limb-extent: " & _
                Trim$(Str$(dLxmn)) & "," & Trim$(Str$(dLymn)) & "," & _
                Trim$(Str$(dLxmx)) & "," & Trim$(Str$(dLymx))
        End If
    End If

'---- Projection settings
    eProjCode = ThisWorkbook.Maps.MapsProjections.GetProjectionCodeFromProj4(sInfo)
    With mxSrcSht
        .SetSettingsProjectionInfo sProjectionInfo
        .SetSettingsProjectionCode eProjCode
        .SetSettingsProjectionType ThisWorkbook.Maps.MapsProjections.GetLabel(eProjCode)
        .SetSettingsBackFrameGeometry ThisWorkbook.Maps.MapsProjections.GetBackFrameGeometry(eProjCode, sProj4)
    End With

'---- Geocoding, when the dump carries WGS84 bounds
    If Me.ParseMapshaperBounds(sInfo, dW, dS, dE, dN) Then
        With mxSrcSht
            .SetSettingsGeocodingWest dW: .SetSettingsGeocodingSouth dS
            .SetSettingsGeocodingEast dE: .SetSettingsGeocodingNorth dN
            .SetSettingsGeocodingIsAvailable True
        End With
    End If

    ApplySvgGeoreferencing = True

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsSvgImport.ApplySvgGeoreferencing", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Reads one numeric proj4 token
'-- Prerequisites : none
'-- Invoked       : Me>ParseMapshaperProjectedBounds, >ParseMapshaperProjParams
'-- Args          : sInfo - the text to scan ; sKey - the token key, e.g. "+lon_0="
'-- Returns       : the value, 0 when the key is absent
'----------------------------------------------------------
Private Function Proj4Num(ByVal sInfo As String, ByVal sKey As String) As Double

    On Error GoTo ErrH:

Dim lPos    As Long, i As Long
Dim sChar   As String, sTok As String

    lPos = InStr(1, sInfo, sKey, vbTextCompare): If lPos = 0 Then Exit Function

    For i = lPos + Len(sKey) To Len(sInfo)
        sChar = Mid$(sInfo, i, 1)
        If sChar Like "[0-9]" Or sChar = "-" Or sChar = "." Then sTok = sTok & sChar Else Exit For
    Next i

    Proj4Num = Val(sTok)

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsSvgImport.Proj4Num", Err.Description, Erl

End Function


'--------------------------
' Localization
'--------------------------

'----------------------------------------------------------
'-- Purpose       : Wrapper for the MapsLocalizer GetText function
'-- Prerequisites : none
'-- Invoked       : Me>CheckSvgFormat
'-- Args          : sTextID - the i18n key
'-- Returns       : the localized text
'----------------------------------------------------------
Private Function GetText(ByVal sTextID As String) As String
    GetText = ThisWorkbook.Maps.MapsLocalizer.GetText(sTextID)
End Function




