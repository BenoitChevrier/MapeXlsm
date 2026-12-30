Attribute VB_Name = "xdevImportSVG"
'******************************************************************************
' MapeXlsm project - (c) B. Chevrier
' SPDX-License-Identifier: LicenseRef-MapeXlsm-1.1
' Licensed under the MapeXlsm License 1.1
' https://mapexlsm.fr/licence
' Third-party notices : see the NOTICE file
'******************************************************************************

'------------------------------------------------------------------------------
'
' Module name   :   xdevMapShaper
' Purpose       :   Drives mapshaper (Node CLI) from VBA : GeoJSON -> SVG + labels + 2x -info -> import + geocoding
' Depends on    :   mxMapSourceSheet, mxMapIDsHandler, gpcDictionary
'                   mapshaper on the PATH (npm i -g mapshaper)
' N.B.          :   Quoting : JS strings (-filter) in 'single' quotes ; lists (-filter-fields) in "double" quotes.
' N.B.          :   Windows : .ps1 + WScript.Shell.Run, -info redirected -> file.
'                   macOS   : do shell script (MacScript) -> returns stdout+stderr directly.
'                   Mac caveats : (a) restricted PATH of do-shell-script -> export PATH= (adjust npm/Homebrew) ;
'                                 (b) Office sandbox -> file access outside the container + shell may require permissions ;
'                                 (c) MacScript deprecated on recent Office -> AppleScriptTask.
'
'------------------------------------------------------------------------------

Option Explicit

'==============================================================================
' Groups-list seeding from the add-in taxonomy
' Maps_Taxonomy is the UN M49 geoscheme, keyed on ISO 3166-1 alpha-3 : a continent
' or sub-region partition is therefore data we already own, not something to type.
' The seeder does not build the sheet : CreateGroupsMatrixSheet already writes the
' metadata, the source key, the code space and columns A/B from the source's sectors.
' It only fills C (group long label), D (group ID) and E (group short label).
'==============================================================================

'-- GMtx columns written here. Deliberate duplication of three private constants of
'   mxMapsGroupsListSheet : a dev seeder must not force them public, and they are
'   asserted by the header row the product code writes
Private Const clGMTX_ROW_FIRSTDATA   As Long = 2
Private Const clGMTX_COL_SOURCEID    As Long = 1
Private Const clGMTX_COL_GRPID       As Long = 3
Private Const clGMTX_COL_GRPLONGLBL  As Long = 4
Private Const clGMTX_COL_GRPSHORTLBL As Long = 5

'-- Maps_Taxonomy columns. Same deliberate duplication (ceRNG_MPSTXO_COL is private)
Private Const clTAXO_COL_CLASS_ID    As Long = 1
Private Const clTAXO_COL_SUB1_ID     As Long = 4
Private Const clTAXO_COL_SUB2_ID     As Long = 7
Private Const clTAXO_COL_ISO3        As Long = 13
Private Const csTAXO_CLASS_ADMIN     As String = "1"   'class node of the world tree


'==============================================================================
' "arg" catalogue : industrialized building of map sources.
' "arg" sheet in the active workbook (authoring) : 1 row = 1 source to build.
'   InitArgSheet            -> creates the sheet + its headers (ready to fill)
'   BuildSourcesFromArgSheet-> reads "arg" + builds each row ticked Build?
' Each source is built in its target sheet (blank, recreated on every run) ;
' the import into the add-in stays a separate step (per source).
'==============================================================================
Private Const csARG_SHEET As String = "arg"
Private Const clARG_HDRROW As Long = 1
Private Const clARG_FIRSTDATAROW As Long = 2

'-- The target sheet name is checked against the naming grammar S_<FOURN>_<CONT>_<TERR>_<PROJ>.
'   Reference sheets read by codename, their columns found by header
Private Const csSRCNAME_KIND         As String = "S"
Private Const ciSRCNAME_TOKENS       As Long = 5
Private Const ciSHEET_NAME_MAXLEN    As Long = 31
Private Const csREF_PROVIDERS        As String = "MapsProviders"
Private Const csREF_CODESPACES       As String = "MapsCodeSpaces"
Private Const csREF_HDR_PROVIDERCODE As String = "Provider Code"
Private Const csREF_HDR_ROLES        As String = "Roles"
Private Const csREF_HDR_CODESPACE    As String = "Code Space"
Private Const csREF_HDR_LEVELTOKEN   As String = "Level Token"
Private Const csREF_ROLE_GEOMETRY    As String = "Geometry"

'-- The geodata root : twin of dist/scripts/geodata/_common/paths.py (same variable, same folder names,
'   same search). A renamed data folder is renamed on both sides
Private Const csGEODATA_ENV          As String = "MAPEXLSM_GEODATA"
Private Const csGEODATA_DIR          As String = "_geodata"
Private Const csGEODATA_RAW          As String = "2. Raw geodata sources"

'-- The mapshaper version the sources are rebuilt with : another one simplifies, clips and places
'   inner points differently. Twin of dist/scripts/geodata/_common/mapshaper.py version
Private Const csMAPSHAPER_VERSION    As String = "0.7.51"

Private Enum ceRNG_SVGIMP_COL_ARGMTS
    ceRNG_SVGIMP_COL_ARGMT_BUILD = 1          'x/true -> build ; empty -> skip
    ceRNG_SVGIMP_COL_ARGMT_TARGETSHEET        'name of the blank host sheet : S_<FOURN>_<CONT>_<TERR>_<PROJ>
    ceRNG_SVGIMP_COL_ARGMT_CODENAME           'library codename of the source the row rebuilds (MapS....) ; may be empty
    ceRNG_SVGIMP_COL_ARGMT_LABEL              'map label ; mandatory
    ceRNG_SVGIMP_COL_ARGMT_GEOJSON            'path of the .geojson, relative to the arg workbook (anchor column)
    ceRNG_SVGIMP_COL_ARGMT_FILTER             'JS -filter expression
    ceRNG_SVGIMP_COL_ARGMT_IDFIELD
    ceRNG_SVGIMP_COL_ARGMT_EPSG               '"EPSG:xxxx" or "+proj=..."
    ceRNG_SVGIMP_COL_ARGMT_LEVELS             '"N0|N1|..."
    ceRNG_SVGIMP_COL_ARGMT_NAMEFIELD          'optional
    ceRNG_SVGIMP_COL_ARGMT_SIMPLIFY           'mapshaper -simplify percentage ; empty = none
    ceRNG_SVGIMP_COL_ARGMT_FRAME
    ceRNG_SVGIMP_COL_ARGMT_DEBUG
    ceRNG_SVGIMP_COL_ARGMT_SOURCE
    ceRNG_SVGIMP_COL_ARGMT_LICENCE            'text or i18n key
    ceRNG_SVGIMP_COL_ARGMT_ATTRIBUTION
    ceRNG_SVGIMP_COL_ARGMT_SRCLASTMOD
    ceRNG_SVGIMP_COL_ARGMT_TAXONOMYID         'taxonomy node ID ("1", "2|150", "1|150|155|250")
    ceRNG_SVGIMP_COL_ARGMT_MAPLANG            'map language, short code ("FR") -> LCID via ArgLangLCID
    ceRNG_SVGIMP_COL_ARGMT_DYNGROUPS          'x = dynamic groups
    ceRNG_SVGIMP_COL_ARGMT_PAPER              '"A4" / "A3"
    ceRNG_SVGIMP_COL_ARGMT_ORIENT             '"P" / "L"
    ceRNG_SVGIMP_COL_ARGMT_TRANSLATIONS       '"NAME_EN:EN|NAME_DE:DE|..." ; empty = no matrix
    ceRNG_SVGIMP_COL_ARGMT_OVERLAYS
    ceRNG_SVGIMP_COL_ARGMT_GROUPFIELD         'group field : "CONTINENT" (auto IDs G01..) or
                                 '"CONTINENT:Africa=AFR|Europe=EUR|..." (explicit IDs,
                                 'length <= PaddedIDLength) ; empty = no groups
    ceRNG_SVGIMP_COL_ARGMT_CODESPACES         'code space per level : "1=ISO-3166-1-A3|2=EU-NUTS-2024-L1".
                                 'MANDATORY : an undeclared source would match no groups
                                 'list, whatever it holds
End Enum

Private Enum ceRNG_TRNSMX_COL
    ceRNG_TRNSMX_COL_KEY = 1           'item key
    ceRNG_TRNSMX_COL_TEXTTYPE          'text type
    ceRNG_TRNSMX_COL_FIRSTLANG         'first language column (native) ; translators append 4, 5, ...
    ceRNG_TRNSMX_COL_FIRSTTRANSLATION  'first translation column (col 3 holds the native text)
End Enum

Private Enum ceRNG_TRNSMX_ROW
    ceRNG_TRNSMX_ROW_HEADER = 1        'language headers row
    ceRNG_TRNSMX_ROW_FIRSTDATA         'first data row
End Enum


'--------------------------------------
' Methods
'--------------------------------------

'----------------------------------------------------------
'-- Purpose       : Reads the arg sheet and builds the first row ticked Build? into its target sheet,
'                   created blank
'-- Prerequisites : none
'-- Invoked       : xdevUtils>wk78
'-- Args          : none
'-- N.B           : one source at a time : only one TestingMap can exist
'-- N.B           : the GeoJson and Overlays paths are relative to the geodata root (Me>GeodataRoot) ;
'                   the target sheet name is checked against the naming grammar before anything is built
'                   (Me>CheckSourceSheetName)
'----------------------------------------------------------
Public Sub BuildSourcesFromArgSheet()

    On Error GoTo ErrH:

Dim wsArg As Worksheet, vArg As Variant
Dim lLast As Long, r As Long, i As Long
Dim sTarget As String, sSimplify As String, sTaxoID As String, sGroupField As String
Dim sCodeSpaces As String, sLabel As String, sDirPath As String
Dim eBgMode As peOBJ_MTYPES_BGSMODES
Dim sMapLanguage As String

    On Error Resume Next
    Set wsArg = ActiveWorkbook.Worksheets(csARG_SHEET)
    On Error GoTo ErrH:
    If wsArg Is Nothing Then Err.Raise vbObjectError + 941, "xdevImportSVG.BuildSourcesFromArgSheet", _
        "Sheet '" & csARG_SHEET & "' missing from the active workbook (run InitArgSheet)."

    lLast = wsArg.Cells(wsArg.Rows.Count, ceRNG_SVGIMP_COL_ARGMT_GEOJSON).End(xlUp).Row
    If lLast < clARG_FIRSTDATAROW Then Err.Raise vbObjectError + 942, _
        "xdevImportSVG.BuildSourcesFromArgSheet", "No row to build in '" & csARG_SHEET & "'."
    vArg = wsArg.Range(wsArg.Cells(clARG_FIRSTDATAROW, 1), _
                       wsArg.Cells(lLast, ceRNG_SVGIMP_COL_ARGMT_CODESPACES)).Value2

'---- First ticked row (one source at a time : a single TestingMap possible)
    For i = 1 To UBound(vArg, 1)
        If ArgBool(vArg(i, ceRNG_SVGIMP_COL_ARGMT_BUILD)) And Len(Trim$(CStr(vArg(i, ceRNG_SVGIMP_COL_ARGMT_GEOJSON)))) > 0 Then Exit For
    Next i
    If i > UBound(vArg, 1) Then Err.Raise vbObjectError + 943, _
        "xdevImportSVG.BuildSourcesFromArgSheet", "No row ticked 'Build? = x'."
    r = clARG_FIRSTDATAROW + i - 1

    sTarget = Trim$(CStr(vArg(i, ceRNG_SVGIMP_COL_ARGMT_TARGETSHEET)))
    sSimplify = Trim$(CStr(vArg(i, ceRNG_SVGIMP_COL_ARGMT_SIMPLIFY)))
    sTaxoID = Trim$(CStr(vArg(i, ceRNG_SVGIMP_COL_ARGMT_TAXONOMYID)))
    eBgMode = Val(CStr(vArg(i, ceRNG_SVGIMP_COL_ARGMT_FRAME)))
    sGroupField = Trim$(CStr(vArg(i, ceRNG_SVGIMP_COL_ARGMT_GROUPFIELD)))
    sCodeSpaces = Trim$(CStr(vArg(i, ceRNG_SVGIMP_COL_ARGMT_CODESPACES)))
    If eBgMode < peOBJ_MTYPES_BGSMODE_NONE Then eBgMode = peOBJ_MTYPES_BGSMODE_NONE

    sLabel = Trim$(CStr(vArg(i, ceRNG_SVGIMP_COL_ARGMT_LABEL)))
    If Len(sLabel) = 0 Then Err.Raise vbObjectError + 946, "xdevImportSVG.BuildSourcesFromArgSheet", _
        "Row " & r & " of '" & csARG_SHEET & "' has no map label : fill the Label column."
    CheckSourceSheetName sTarget, sCodeSpaces

    '-- the GeoJson and Overlays paths are relative to the geodata root
    sDirPath = GeodataRoot(wsArg.Parent.Path)
    
'---- 1/ Blank source sheet from the template (the AddNewMapSourceSheet mechanics, without the form)
    Application.ScreenUpdating = False
    With ThisWorkbook.Maps
        .MapsLibraries.CopySheetToActiveWorkbook .MapsSheets.TemplateSheet(peOBJ_MTYPES_SHTTYPE_MAPSOURCE)
    End With
    ActiveSheet.Name = sTarget

'---- 2/ The settings of the form, from arg (same setters as ufAddNewMapSource.QueryClose)
    '-- a short language code, or the source-language sentinel of the multilingual sources
    sMapLanguage = Trim$(CStr(vArg(i, ceRNG_SVGIMP_COL_ARGMT_MAPLANG)))
    If StrComp(sMapLanguage, ThisWorkbook.Maps.MapsLocalizer.SourceLanguageCode, vbTextCompare) = 0 Then
        sMapLanguage = ThisWorkbook.Maps.MapsLocalizer.SourceLanguageCode
    Else
        sMapLanguage = CStr(ArgLangLCID(sMapLanguage))
    End If
    Dim mxStg As New mxMapSourceSheet
    With mxStg
        .SourceSheetName = sTarget
        .IsSourceInVisibleWorkbook = True
        .AuthoringSourceCodeName = ActiveSheet.CodeName
        .SetSettingsMapLabel sLabel
        .SetSettingsMapLanguage sMapLanguage
        .SetSettingsGroupsAreStatic (Len(sGroupField) > 0) Or Not ArgBool(vArg(i, ceRNG_SVGIMP_COL_ARGMT_DYNGROUPS))
        .SetSettingsDefaultPaperFormat ArgPaperSize(CStr(vArg(i, ceRNG_SVGIMP_COL_ARGMT_PAPER)))
        .SetSettingsDefaultPaperOrientation ArgOrientation(CStr(vArg(i, ceRNG_SVGIMP_COL_ARGMT_ORIENT)))
        If Len(sTaxoID) > 0 Then .SetSettingsMapTaxonomyID sTaxoID
    End With

'---- 3/ Build mapshaper -> import -> settings (existing)
    BuildSourceFromGeoJson _
        sDirPath, _
        sTarget, _
        CStr(vArg(i, ceRNG_SVGIMP_COL_ARGMT_GEOJSON)), _
        CStr(vArg(i, ceRNG_SVGIMP_COL_ARGMT_FILTER)), _
        CStr(vArg(i, ceRNG_SVGIMP_COL_ARGMT_IDFIELD)), _
        CStr(vArg(i, ceRNG_SVGIMP_COL_ARGMT_EPSG)), _
        CStr(vArg(i, ceRNG_SVGIMP_COL_ARGMT_LEVELS)), _
        CStr(vArg(i, ceRNG_SVGIMP_COL_ARGMT_NAMEFIELD)), _
        sSimplify, _
        eBgMode, _
        ArgBool(vArg(i, ceRNG_SVGIMP_COL_ARGMT_DEBUG)), _
        CStr(vArg(i, ceRNG_SVGIMP_COL_ARGMT_SOURCE)), _
        CStr(vArg(i, ceRNG_SVGIMP_COL_ARGMT_LICENCE)), _
        CStr(vArg(i, ceRNG_SVGIMP_COL_ARGMT_ATTRIBUTION)), _
        ArgDateStr(vArg(i, ceRNG_SVGIMP_COL_ARGMT_SRCLASTMOD)), _
        Trim$(CStr(vArg(i, ceRNG_SVGIMP_COL_ARGMT_TRANSLATIONS))), _
        True, _
        Trim$(CStr(vArg(i, ceRNG_SVGIMP_COL_ARGMT_OVERLAYS))), _
        sGroupField, _
        sCodeSpaces

'---- 4/ Automatic checks (the ribbon's btControlMapSource sequence)
    ActiveWorkbook.Sheets(sTarget).Activate
    Set ThisWorkbook.Maps.TestingMap = New mxMap
    If Not ThisWorkbook.Maps.TestingMap.MapSourceSheet.ControlNewMapSourceSheet Then
        Application.ScreenUpdating = True
        Exit Sub                                  'the checks already displayed their diagnosis
    End If

'---- 5/ Automatic test drawing (the ribbon's btTestMapDrawing sequence)
    Application.ScreenUpdating = True
    ThisWorkbook.Maps.TestingMap.MapSourceSheet.TestMapDrawing 10

'---- 6/ Stamp : the row is built ; the add-in import stays manual (Import button)
    wsArg.Cells(r, ceRNG_SVGIMP_COL_ARGMT_BUILD) = "ok"
    MsgBox "Source '" & sTarget & "' built + checked + test drawing OK." & vbCrLf & _
           "Inspect the drawing, then use the ribbon's 'Import' button.", vbInformation

    Exit Sub

ErrH:
    Application.ScreenUpdating = True: Application.DisplayAlerts = True
    fmodErrors_DisplayError Err.Number, Err.Source, "xdevImportSVG.BuildSourcesFromArgSheet", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Builds a map source sheet from a GeoJSON file through mapshaper : filter, simplify,
'                   project, export the SVG and the labels, then control, import and geocode
'-- Prerequisites : mapshaper 0.7.51 on the PATH (Me>CheckMapshaperVersion)
'-- Invoked       : Me>BuildSourcesFromArgSheet
'-- Args          : sDirPath          - the geodata root, separator included (Me>GeodataRoot)
'                   sGeoJson          - the file, relative to sDirPath
'                   sTargetSheetName  - the blank target sheet
'                   the others        - one arg sheet column each (see InitArgSheet)
'----------------------------------------------------------
Public Sub BuildSourceFromGeoJson( _
        ByVal sDirPath, _
        ByVal sTargetSheetName As String, _
        ByVal sGeoJson As String, _
        ByVal sFilter As String, _
        ByVal sIdField As String, _
        ByVal sEpsg As String, _
        ByVal sLevels As String, _
        Optional ByVal sNameField As String = "", _
        Optional ByVal sSimplify As String = "", _
        Optional ByVal eBgMode As peOBJ_MTYPES_BGSMODES = peOBJ_MTYPES_BGSMODE_NONE, _
        Optional ByVal bDebug As Boolean = False, _
        Optional ByVal sSource As String = "", _
        Optional ByVal sLicence As String = "", _
        Optional ByVal sAttribution As String = "", _
        Optional ByVal sSourceLastModified As String = "", _
        Optional ByVal sTranslations As String = "", _
        Optional ByVal bSilent As Boolean = False, _
        Optional ByVal sOverlays As String = "", _
        Optional ByVal sGroupField As String = "", _
        Optional ByVal sCodeSpaces As String = "")
        
    On Error GoTo ErrH:

Dim mxSrcSht As mxMapSourceSheet
Dim vLabels As Variant
Dim sSep As String, sTmp As String, sSvg, sCsv As String, sInfo As String, sComboSvg
Dim sCore As String, sInfoTxt As String, sTrans As String
Dim sOverlayInputs As String, sOverlayTags As String
Dim lOverlays As Long
Dim bCombo As Boolean
Dim sComboSvgText As String
Dim sUnknownSpaces As String

    '-- portable temp + separator
    sSep = Application.PathSeparator
    sTmp = fmodFilesFunctions.GetTempDir()
    If Len(sTmp) > 0 Then If Right$(sTmp, 1) = sSep Then sTmp = Left$(sTmp, Len(sTmp) - 1)
    sSvg = sTmp & sSep & "mx_src.svg"
    sCsv = sTmp & sSep & "mx_labels.csv"
    sInfo = sTmp & sSep & "mx_info.txt"
    sComboSvg = sTmp & sSep & "mx_combo.svg"
    sTrans = sTmp & sSep & "mx_trans_" & sTargetSheetName & ".tsv"
    sGeoJson = sDirPath & sGeoJson


    Dim bOcean As Boolean
    bOcean = (eBgMode = peOBJ_MTYPES_BGSMODE_OCEAN Or eBgMode = peOBJ_MTYPES_BGSMODE_OCEANFRAME)

    '-- purges the outputs of a previous run
    On Error Resume Next: Kill sSvg: Kill sCsv: Kill sInfo: Kill sComboSvg: Kill sTrans: On Error GoTo ErrH:

    lOverlays = BuildOverlayFragments(sDirPath, sOverlays, sIdField, bOcean, sOverlayInputs, sOverlayTags)
    bCombo = bOcean Or (lOverlays > 0)

    '-- A source must declare the code space of its levels. Loud here, before mapshaper
    '   runs : an undeclared source would silently match no groups list at all
    If Len(Trim$(sCodeSpaces)) = 0 Then _
        Err.Raise peERR_ERRHDL_CODENBR_CODESPACEMALFORMED, "xdevImportSVG.BuildSourceFromGeoJson", _
            "No code space declared for '" & sTargetSheetName & "'. Fill the CodeSpaces " & _
            "column, e.g. ""1=ISO-3166-1-A3"" or ""1=EU-NUTS-2024-L0|2=EU-NUTS-2024-L1""."

    '-- ... and every space it declares must be in the reference data : checked
    '   here too, so that a mistyped space does not cost a mapshaper run first
    sUnknownSpaces = ThisWorkbook.Maps.MapsCodeSpacesSheet.UnknownCodeSpacesOf(sCodeSpaces)
    If Len(sUnknownSpaces) > 0 Then _
        Err.Raise peERR_ERRHDL_CODENBR_CODESPACEENTRYUNKNOWN, "xdevImportSVG.BuildSourceFromGeoJson", _
            "Code space(s) not in the reference data for '" & sTargetSheetName & "' : " & _
            sUnknownSpaces & ". Add them to Maps_CodeSpaces first, or fix the CodeSpaces column."

    '-- the version the sources are rebuilt with, checked before the run : another one gives
    '   another geometry without any error
    CheckMapshaperVersion

    '-- group spec : the field name feeds mapshaper ; the full spec (with its optional
    '   Val=ID mapping) rides through to the import. CSV column order is the
    '   -filter-fields order : id, ctr, bbox, [group], [name] - name stays last
    Dim sGroupName As String, lColon As Long
    sGroupName = Trim$(sGroupField)
    lColon = InStr(sGroupName, ":")
    If lColon > 0 Then sGroupName = Trim$(Left$(sGroupName, lColon - 1))


'---- N.B: the extra -i must sit right after the land input, as validated by hand. It becomes
'     the current target, so the land -filter and -each need an explicit target=land - which
'     is a no-op when no overlay is declared
'---- N.B: mxlimb is a whole-globe rectangle created before the projection and reprojected with everything
'     else : its bounds are the projection's limb, on which the map places its background. "densify" makes
'     them those of its curved edges, not of its corners
'   It is measured after land's own -info, since ParseMapshaperProjectedBounds takes the second "Bounds",
'   which must remain land's. Then it is dropped before any -o, or the "-o target=*" of the combo export would
'   take it
    sCore = "mapshaper -i """ & sGeoJson & """ name=land" & sOverlayInputs & _
        IIf(Len(sFilter) > 0, " -filter """ & sFilter & """ target=land", "") & _
        " -each ""mx_refpt=this.innerX+';'+this.innerY, mx_bbox=this.bounds.join(';')"" target=land" & _
        " -info" & _
        IIf(bOcean, " -rectangle ""bbox=-180,-90,180,90"" name=ocean", "") & _
        " -rectangle ""bbox=-180,-90,180,90"" name=mxlimb" & _
        " -proj " & sEpsg & " densify target=*" & _
        " -target land" & IIf(Len(sSimplify) > 0, " -simplify " & sSimplify & " keep-shapes", "") & " -info" & _
        " -info target=mxlimb" & _
        " -drop target=mxlimb" & _
        sOverlayTags & _
        IIf(bOcean, " -each """ & sIdField & "='__OCEAN__'"" target=ocean", "") & _
        " -o format=svg id-field=" & sIdField & " """ & sSvg & """ target=land" & _
        IIf(bCombo, " -o format=svg id-field=" & sIdField & " """ & sComboSvg & """ target=*", "") & _
        IIf(Len(sTranslations) > 0, " -o format=tsv """ & sTrans & """ target=land", "") & _
        " -filter-fields """ & sIdField & ",mx_refpt,mx_bbox" & _
            IIf(Len(sGroupName) > 0, "," & sGroupName, "") & _
            IIf(Len(sNameField) > 0, "," & sNameField, "") & """ target=land -o format=csv """ & sCsv & """ target=land"
        
    Set mxSrcSht = New mxMapSourceSheet
    mxSrcSht.SourceSheetName = sTargetSheetName
    mxSrcSht.IsSourceInVisibleWorkbook = True                'source in the visible workbook (authoring mode)
    mxSrcSht.AuthoringSourceCodeName = ActiveWorkbook.Sheets(sTargetSheetName).CodeName  'pinned by codename (as the wizard does)

    '=== run + -info capture : OS-specific ==============================
    #If Mac Then
        '-- do shell script returns stdout+stderr -> the -info directly (no .ps1, no -info file)
        Dim sBash As String
        sBash = "export PATH=/usr/local/bin:/opt/homebrew/bin:$PATH; " & sCore & " 2>&1"
        sInfoTxt = MacScript("do shell script """ & Replace(sBash, """", "\""") & """")
    #Else
        Dim sPs1 As String, ff As Integer, wsh As Object
        sPs1 = sTmp & sSep & "mx_run.ps1"
        ff = FreeFile
        Open sPs1 For Output As #ff
            Print #ff, sCore & " *>&1 | Out-File -FilePath """ & sInfo & """ -Encoding utf8"
            If bDebug Then Print #ff, "Get-Content """ & sInfo & """; Read-Host 'Done - press Enter'"
            Print #ff, "exit $LASTEXITCODE"
        Close #ff
        Set wsh = CreateObject("WScript.Shell")
        wsh.Run "powershell -ExecutionPolicy Bypass -File """ & sPs1 & """", IIf(bDebug, 1, 0), True
        If Len(Dir$(sInfo)) > 0 Then sInfoTxt = fmodFilesFunctions.ReadFileUtf8(sInfo)
    #End If
    '========================================================================

    '=== common : check + import + geocoding ===
    If Len(Dir$(sSvg)) = 0 Then _
        Err.Raise vbObjectError + 940, "xdevImportSVG.BuildSourceFromGeoJson", _
            "mapshaper failed :" & vbCrLf & sInfoTxt

    If Len(Dir$(sCsv)) > 0 Then _
        vLabels = ThisWorkbook.Maps.MapsSvgImport.ReadLabelsCsvUtf8(sCsv, Len(sGroupName) > 0)   'CSV always produced (ctr/bbox)
    '-- ocean requested -> import of the combo (land + __OCEAN__ limb, same coordinate frame :
    '   the ocean becomes a background row aligned by construction) ; otherwise land alone
    If bCombo Then
        ThisWorkbook.Maps.MapsSvgImport.ImportSvgToMapSource mxSrcSht, sComboSvg, sLevels, vLabels, False, , sGroupField
    Else
        ThisWorkbook.Maps.MapsSvgImport.ImportSvgToMapSource mxSrcSht, sSvg, sLevels, vLabels, False, , sGroupField
    End If

    '-- Georeferencing : the same procedure as the interactive import, fed with the land SVG - the
    '   drawing the -info describes - and, for a combo, with the combo the shapes are built from :
    '   its "land" layer (name=land in sCore) gives the SVG box. False means the drawn extent could
    '   not be computed : nothing was written, and the remedy below is this pipeline's own
    If bCombo Then sComboSvgText = fmodFilesFunctions.ReadWholeFile(sComboSvg)
    If Not ThisWorkbook.Maps.MapsSvgImport.ApplySvgGeoreferencing( _
            mxSrcSht, fmodFilesFunctions.ReadWholeFile(sSvg), sInfoTxt, sComboSvgText, "land") Then
        Err.Raise vbObjectError + 945, "xdevImportSVG.BuildSourceFromGeoJson", _
            "Drawn extent not computed for '" & sTargetSheetName & "' : the source cannot " & _
            "carry its mx-drawn-* annotations, and its geocoding would have no calibration." & _
            vbCrLf & vbCrLf & _
            "Three possible causes, in order of frequency :" & vbCrLf & _
            "1. the requested projection is not a projection for this pipeline - " & _
            "ParseMapshaperProjectedBounds refuses +proj=longlat by contract. " & _
            "For a plate carree, write +proj=eqc ;" & vbCrLf & _
            "2. the produced SVG has no usable viewBox ;" & vbCrLf & _
            "3. the produced SVG has no drawn content at all." & vbCrLf & vbCrLf & _
            "Fix the 'Epsg / proj4' column of the arg row, delete the sheet '" & _
            sTargetSheetName & "', and run again."
    End If

    '-- ocean = from the source (__OCEAN__ row) ; the synthetic one only serves the frame
    mxSrcSht.SetSettingsBackgroundDefaultType peOBJ_MTYPES_BGSMODE_FRAME
    mxSrcSht.SetSettingsBackgroundDefaultNeeded (eBgMode = peOBJ_MTYPES_BGSMODE_FRAME Or eBgMode = peOBJ_MTYPES_BGSMODE_OCEANFRAME)

    '-- sector code spaces : guarded at entry, so it is always set here
    mxSrcSht.SetSettingsLevelCodeSpaces Trim$(sCodeSpaces)

    '-- source metadata (catalogue) : filled in when provided
    If Len(sSource) > 0 Then mxSrcSht.SetSettingsMapCreditSourceName sSource
    If Len(sLicence) > 0 Then mxSrcSht.SetSettingsMapCreditLicence sLicence
    If Len(sAttribution) > 0 Then mxSrcSht.SetSettingsMapCreditAttribution sAttribution
    If Len(sSourceLastModified) > 0 Then mxSrcSht.SetSettingsMapCreditSourceLastModified sSourceLastModified
    '-- project dates (ISO) : MapAddInAddingDate only once, LastModified on every (re)build
    If Len(mxSrcSht.GetSettingsMapAddInAddingDate) = 0 Then mxSrcSht.SetSettingsMapAddInAddingDate Format$(Date, "yyyy-mm-dd")
    mxSrcSht.SetSettingsMapCreditSourceLastModifiedInAddIn Format$(Date, "yyyy-mm-dd")

     If Not bSilent Then MsgBox "Source built : " & ActiveSheet.Name, vbInformation
    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "xdevImportSVG.BuildSourceFromGeoJson", Err.Description, Erl
End Sub

'----------------------------------------------------------
'-- Purpose       : Raises unless the mapshaper on the PATH is the version the sources are rebuilt with
'-- Prerequisites : mapshaper on the PATH
'-- Invoked       : Me>BuildSourceFromGeoJson
'-- Args          : none
'-- N.B           : checked at every build, never cached : "mapshaper -v" takes well under a second,
'                   and a cache would outlive a reinstall made during the session
'----------------------------------------------------------
Private Sub CheckMapshaperVersion()

    On Error GoTo ErrH:

Dim sFound  As String

    #If Mac Then
        sFound = MacScript("do shell script ""export PATH=/usr/local/bin:/opt/homebrew/bin:$PATH; mapshaper -v 2>&1""")
    #Else
        Dim sTmp As String
        Dim sOut As String
        sTmp = fmodFilesFunctions.GetTempDir()
        If Right$(sTmp, 1) = Application.PathSeparator Then sTmp = Left$(sTmp, Len(sTmp) - 1)
        sOut = sTmp & Application.PathSeparator & "mx_mapshaper_version.txt"
        If Len(Dir$(sOut)) > 0 Then Kill sOut
        CreateObject("WScript.Shell").Run "cmd /c mapshaper -v > """ & sOut & """ 2>&1", 0, True
        If Len(Dir$(sOut)) > 0 Then sFound = fmodFilesFunctions.ReadFileUtf8(sOut)
    #End If
    sFound = Trim$(Replace(Replace(sFound, vbCr, ""), vbLf, ""))

    If sFound <> csMAPSHAPER_VERSION Then Err.Raise vbObjectError + 950, "xdevImportSVG.CheckMapshaperVersion", _
        "mapshaper " & csMAPSHAPER_VERSION & " is required to rebuild the sources, found '" & sFound & "'." & vbCrLf & _
        "Install it with : npm install -g mapshaper@" & csMAPSHAPER_VERSION

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "xdevImportSVG.CheckMapshaperVersion", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Turns the arg-sheet Overlays declaration into two mapshaper fragments :
'                   the extra inputs (before -proj, sources are in degrees) and the id tags
'                   (after -proj). Same pattern as the ocean limb, generalised to n layers
'-- Prerequisites : none
'-- Invoked       : Me>BuildSourceFromGeoJson
'-- Args          : sOverlaysFilesDir - the folder the overlay paths are relative to
'                   sOverlays - raw cell value, "TYPE;path[;filter]" items separated by "|",
'                               TYPE in OCEAN, LAKE, RIVER, LAND.
'                               ";" separates fields because Windows paths carry ":" - the
'                               house separator would collide with the drive letter
'                   sIdField  - the land id field, reused to tag the overlay features. It
'                               need not exist on them : -each creates it, as for the ocean
'                   bSyntheticOcean - the row also asks for the whole-globe ocean (background
'                               mode 2 or 4) : an OCEAN overlay then raises, two oceans would overlap
'                   sInputs   - out : the "-i ... name=... combine-files" block
'                   sTags     - out : the "-each ... target=..." block
'-- Returns       : count of declared overlays (0 = none)
'----------------------------------------------------------
Private Function BuildOverlayFragments( _
    ByVal sOverlaysFilesDir As String, _
    ByVal sOverlays As String, _
    ByVal sIdField As String, _
    ByVal bSyntheticOcean As Boolean, _
    ByRef sInputs As String, _
    ByRef sTags As String) As Long

    On Error GoTo ErrH:

Dim avItems     As Variant
Dim avFields    As Variant
Dim i           As Long
Dim lCount      As Long
Dim sType       As String
Dim sPath       As String
Dim sFilter     As String
Dim sLayer      As String

    sInputs = vbNullString
    sTags = vbNullString
    If Len(Trim$(sOverlays)) = 0 Then Exit Function

    avItems = Split(sOverlays, "|")
    For i = LBound(avItems) To UBound(avItems)
        If Len(Trim$(avItems(i))) > 0 Then

'---- Limit 3 : the filter may itself contain ";"
            avFields = Split(avItems(i), ";", 3)
            If UBound(avFields) < 1 Then _
                Err.Raise vbObjectError + 930, "xdevImportSVG.BuildOverlayFragments", _
                    "Overlay needs at least TYPE;path : [" & avItems(i) & "]"

            sType = UCase$(Trim$(avFields(0)))
            sPath = Trim$(avFields(1)): sPath = sOverlaysFilesDir & sPath
            sFilter = vbNullString
            If UBound(avFields) = 2 Then sFilter = Trim$(avFields(2))

            Select Case sType
                Case "OCEAN"
                    If bSyntheticOcean Then _
                        Err.Raise vbObjectError + 933, "xdevImportSVG.BuildOverlayFragments", _
                            "OCEAN overlay declared with a background mode that adds the whole-globe " & _
                            "ocean (2 or 4) : set the Frame column to 1 or 3"
                Case "LAKE", "RIVER", "LAND"
                Case Else
                    Err.Raise vbObjectError + 931, "xdevImportSVG.BuildOverlayFragments", _
                        "Unknown overlay type [" & sType & "] : expected OCEAN, LAKE, RIVER or LAND"
            End Select

            If Len(Dir$(sPath)) = 0 Then _
                Err.Raise vbObjectError + 932, "xdevImportSVG.BuildOverlayFragments", _
                    "Overlay file not found : [" & sPath & "]"

            lCount = lCount + 1
'---- One numbered mapshaper layer per declaration : two LAKE files stay distinct
            sLayer = LCase$(sType) & CStr(lCount)

            sInputs = sInputs & " -i """ & sPath & """ name=" & sLayer & " combine-files"
            If Len(sFilter) > 0 Then _
                sInputs = sInputs & " -filter """ & sFilter & """ target=" & sLayer
            sTags = sTags & " -each """ & sIdField & "='__" & sType & "__'"" target=" & sLayer

        End If
    Next

    BuildOverlayFragments = lCount

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "xdevImportSVG.BuildOverlayFragments", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Creates the arg sheet in the active workbook, or rewrites its headers ; not
'                   destructive : the example row is written only when the first data row is empty
'-- Prerequisites : none
'-- Invoked       : -
'-- Args          : none
'----------------------------------------------------------
Public Sub InitArgSheet()

    On Error GoTo ErrH:

Dim ws As Worksheet
    On Error Resume Next
    Set ws = ActiveWorkbook.Worksheets(csARG_SHEET)
    On Error GoTo ErrH:
    If ws Is Nothing Then
        Set ws = ActiveWorkbook.Worksheets.Add
        ws.Name = csARG_SHEET
    End If

    With ws
        .Cells(clARG_HDRROW, ceRNG_SVGIMP_COL_ARGMT_BUILD) = "Build? (x)"
        .Cells(clARG_HDRROW, ceRNG_SVGIMP_COL_ARGMT_TARGETSHEET) = "Target sheet (S_FOURN_CONT_TERR_PROJ)"
        .Cells(clARG_HDRROW, ceRNG_SVGIMP_COL_ARGMT_CODENAME) = "Codename"
        .Cells(clARG_HDRROW, ceRNG_SVGIMP_COL_ARGMT_LABEL) = "Label"
        .Cells(clARG_HDRROW, ceRNG_SVGIMP_COL_ARGMT_GEOJSON) = "GeoJson (path from the geodata root)"
        .Cells(clARG_HDRROW, ceRNG_SVGIMP_COL_ARGMT_FILTER) = "Filter (JS)"
        .Cells(clARG_HDRROW, ceRNG_SVGIMP_COL_ARGMT_IDFIELD) = "IdField"
        .Cells(clARG_HDRROW, ceRNG_SVGIMP_COL_ARGMT_EPSG) = "Epsg / proj4"
        .Cells(clARG_HDRROW, ceRNG_SVGIMP_COL_ARGMT_LEVELS) = "Levels (N0|N1|...)"
        .Cells(clARG_HDRROW, ceRNG_SVGIMP_COL_ARGMT_NAMEFIELD) = "NameField"
        .Cells(clARG_HDRROW, ceRNG_SVGIMP_COL_ARGMT_SIMPLIFY) = "Simplify (%)"
        .Cells(clARG_HDRROW, ceRNG_SVGIMP_COL_ARGMT_FRAME) = "Frame? (x)"
        .Cells(clARG_HDRROW, ceRNG_SVGIMP_COL_ARGMT_DEBUG) = "Debug? (x)"
        .Cells(clARG_HDRROW, ceRNG_SVGIMP_COL_ARGMT_SOURCE) = "Source"
        .Cells(clARG_HDRROW, ceRNG_SVGIMP_COL_ARGMT_LICENCE) = "Licence"
        .Cells(clARG_HDRROW, ceRNG_SVGIMP_COL_ARGMT_ATTRIBUTION) = "Attribution"
        .Cells(clARG_HDRROW, ceRNG_SVGIMP_COL_ARGMT_SRCLASTMOD) = "Source Last Modified"
        .Cells(clARG_HDRROW, ceRNG_SVGIMP_COL_ARGMT_TAXONOMYID) = "TaxonomyID"
        .Cells(clARG_HDRROW, ceRNG_SVGIMP_COL_ARGMT_MAPLANG) = "Map language (FR|EN|DE... or SrcLang)"
        .Cells(clARG_HDRROW, ceRNG_SVGIMP_COL_ARGMT_DYNGROUPS) = "Dyn groups? (x)"
        .Cells(clARG_HDRROW, ceRNG_SVGIMP_COL_ARGMT_PAPER) = "Paper"
        .Cells(clARG_HDRROW, ceRNG_SVGIMP_COL_ARGMT_ORIENT) = "Orientation (P/L)"
        .Cells(clARG_HDRROW, ceRNG_SVGIMP_COL_ARGMT_TRANSLATIONS) = "Translations (field:lang|...)"
        .Cells(clARG_HDRROW, ceRNG_SVGIMP_COL_ARGMT_OVERLAYS) = "Overlays (TYPE;path[;filter]|...)"
        .Cells(clARG_HDRROW, ceRNG_SVGIMP_COL_ARGMT_GROUPFIELD) = "GroupField (field[:Val=ID|...])"
        .Cells(clARG_HDRROW, ceRNG_SVGIMP_COL_ARGMT_CODESPACES) = "CodeSpaces (level=space|...) required"
        .Rows(clARG_HDRROW).Font.Bold = True

        If Len(Trim$(CStr(.Cells(clARG_FIRSTDATAROW, ceRNG_SVGIMP_COL_ARGMT_GEOJSON).Value2))) = 0 Then
            .Cells(clARG_FIRSTDATAROW, ceRNG_SVGIMP_COL_ARGMT_TARGETSHEET) = "S_NE10_N0N1_DEU_LAEA"
            .Cells(clARG_FIRSTDATAROW, ceRNG_SVGIMP_COL_ARGMT_CODENAME) = "MapS0028"
            .Cells(clARG_FIRSTDATAROW, ceRNG_SVGIMP_COL_ARGMT_LABEL) = "Deutschland (LAEA)"
            .Cells(clARG_FIRSTDATAROW, ceRNG_SVGIMP_COL_ARGMT_GEOJSON) = "3. Prepared geojsons\ne10_deu\ne10_deu_sectors.geojson"
            .Cells(clARG_FIRSTDATAROW, ceRNG_SVGIMP_COL_ARGMT_IDFIELD) = "mx_id"
            .Cells(clARG_FIRSTDATAROW, ceRNG_SVGIMP_COL_ARGMT_EPSG) = "EPSG:3035"
            .Cells(clARG_FIRSTDATAROW, ceRNG_SVGIMP_COL_ARGMT_LEVELS) = "Staat|Bundesland"
            .Cells(clARG_FIRSTDATAROW, ceRNG_SVGIMP_COL_ARGMT_NAMEFIELD) = "name_de"
            .Cells(clARG_FIRSTDATAROW, ceRNG_SVGIMP_COL_ARGMT_FRAME) = 3
            .Cells(clARG_FIRSTDATAROW, ceRNG_SVGIMP_COL_ARGMT_SOURCE) = _
                "Natural Earth|https://www.naturalearthdata.com/downloads/10m-cultural-vectors/"
            .Cells(clARG_FIRSTDATAROW, ceRNG_SVGIMP_COL_ARGMT_LICENCE) = "Gemeinfrei"
            .Cells(clARG_FIRSTDATAROW, ceRNG_SVGIMP_COL_ARGMT_ATTRIBUTION) = "Made with Natural Earth"
            .Cells(clARG_FIRSTDATAROW, ceRNG_SVGIMP_COL_ARGMT_SRCLASTMOD) = "2022-05-13"
            .Cells(clARG_FIRSTDATAROW, ceRNG_SVGIMP_COL_ARGMT_TAXONOMYID) = "1|150|155|276"
            .Cells(clARG_FIRSTDATAROW, ceRNG_SVGIMP_COL_ARGMT_MAPLANG) = "DE"
            .Cells(clARG_FIRSTDATAROW, ceRNG_SVGIMP_COL_ARGMT_OVERLAYS) = _
                "OCEAN;3. Prepared geojsons\ne10_deu\ne10_deu_ocean.geojson|" & _
                "LAND;3. Prepared geojsons\ne10_deu\ne10_deu_decor.geojson|" & _
                "LAKE;3. Prepared geojsons\ne10_deu\ne10_deu_lakes.geojson"
            .Cells(clARG_FIRSTDATAROW, ceRNG_SVGIMP_COL_ARGMT_CODESPACES) = "1=EU-NUTS-2024-L0|2=EU-NUTS-2024-L1"
        End If

        .Columns.AutoFit
        .Activate
    End With
    MsgBox "Sheet '" & csARG_SHEET & "' ready. Tick 'Build? = x' on the rows to build, then run BuildSourcesFromArgSheet.", vbInformation

    Exit Sub
ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "xdevImportSVG.InitArgSheet", Err.Description, Erl
End Sub

'-- Destination of source imports : product (shipped catalogue) or user (default).
'   The mode holds for the session : it is read when the ribbon's "Import" is clicked, not at
'   the time the arg row is built. To be re-armed after every Excel restart.
Public Sub SetTargetLibraryToProduct()
    ThisWorkbook.Maps.MapsLibraries.TargetRole = peOBJ_MXTPES_LIBROLE_PRODUCT
    MsgBox "Source imports -> product library.", vbInformation
End Sub

Public Sub SetTargetLibraryToUser()
    ThisWorkbook.Maps.MapsLibraries.TargetRole = peOBJ_MXTPES_LIBROLE_USER
    MsgBox "Source imports -> user library.", vbInformation
End Sub


'----------------------------------------------------------
'-- Purpose       : After an import : creates the translation matrix of the last imported source (arg
'                   row "ok", Translations filled, source without a matrix) and pre-fills it from the
'                   mapshaper TSV - long labels only, the other text types are left to complete
'-- Prerequisites : none
'-- Invoked       : -
'-- Args          : none
'-- N.B           : the editing copy then follows the standard review circuit
'----------------------------------------------------------
Public Sub BuildTranslationMatrixForImportedSource()

    On Error GoTo ErrH:

Dim wsArg As Worksheet, vArg As Variant
Dim oTargetSheet As Worksheet
Dim oSrc As New mxMapSourceSheet
Dim sTarget As String, sSpec As String, sTsv As String, sMtxName As String, sCode As String
Dim lLast As Long, i As Long

    Set wsArg = ActiveWorkbook.Worksheets(csARG_SHEET)
    lLast = wsArg.Cells(wsArg.Rows.Count, ceRNG_SVGIMP_COL_ARGMT_GEOJSON).End(xlUp).Row
    vArg = wsArg.Range(wsArg.Cells(clARG_FIRSTDATAROW, 1), wsArg.Cells(lLast, ceRNG_SVGIMP_COL_ARGMT_TRANSLATIONS)).Value2

'---- First "ok" row with Translations, imported source, no matrix
    For i = 1 To UBound(vArg, 1)
        If UCase$(Trim$(CStr(vArg(i, ceRNG_SVGIMP_COL_ARGMT_BUILD)))) = "OK" _
           And Len(Trim$(CStr(vArg(i, ceRNG_SVGIMP_COL_ARGMT_TRANSLATIONS)))) > 0 Then
            sTarget = Trim$(CStr(vArg(i, ceRNG_SVGIMP_COL_ARGMT_TARGETSHEET)))
            '-- the imported source lives in a library, not in the add-in
            Set oTargetSheet = ThisWorkbook.Maps.MapsLibraries.SheetByName(sTarget)
            '-- a filled Codename must be the one found : a homonym elsewhere is not this row's source
            sCode = Trim$(CStr(vArg(i, ceRNG_SVGIMP_COL_ARGMT_CODENAME)))
            If Not oTargetSheet Is Nothing And Len(sCode) > 0 Then
                If oTargetSheet.CodeName <> sCode Then Err.Raise vbObjectError + 923, _
                    "xdevImportSVG.BuildTranslationMatrixForImportedSource", _
                    "'" & sTarget & "' was found as " & oTargetSheet.CodeName & ", the arg row says " & sCode & "."
            End If
            If Not oTargetSheet Is Nothing Then
                oSrc.SourceSheetCodeName = oTargetSheet.CodeName
                oSrc.SourceSheetName = sTarget
                If Len(oSrc.GetSettingsMapTranslationShtCodeName) = 0 Then
                    sSpec = Trim$(CStr(vArg(i, ceRNG_SVGIMP_COL_ARGMT_TRANSLATIONS)))
                    Exit For
                End If
            End If
        End If
    Next i
    If Len(sSpec) = 0 Then Err.Raise vbObjectError + 921, "xdevImportSVG.BuildTranslationMatrixForImportedSource", _
        "No imported source awaiting a matrix (row 'ok' + Translations, no existing matrix)."

'---- Creates the matrix (structure + native seed, silent) through the standard circuit
    ThisWorkbook.Maps.MapsTranslationAuthoring.CreateTranslationMatrix _
        peOBJ_MTYPES_SHTTYPE_MAPSOURCETRANSLATION, oTargetSheet.CodeName, bSilent:=True

'---- Fills the editing copy from the build's TSV
    sTsv = GetTempDir() & Application.PathSeparator & "mx_trans_" & sTarget & ".tsv"
    '-- the matrix itself lives in a library ; only its editing copy is in the visible
    '   workbook, and both carry the same codename
    '-- resolve the editing copy by codename, not by name : a homonym in the visible workbook
    '   makes Excel suffix the copy " (2)" and the name-based lookup fails
    '-- the matrix does not exist yet : CreateTranslationMatrix built its draft only, and the matrix is
    '   created in the library when the draft is imported. The draft is resolved under its own codename, in
    '   its own workbook, not by name : a homonym makes Excel suffix it " (2)"
    Dim oMtxEditSheet As Worksheet
    Set oMtxEditSheet = ThisWorkbook.Maps.MapsSheets.SetRequiredSheetByCodeName( _
                            ThisWorkbook.Maps.MatrixBeingEditedCopyWorkbook, ThisWorkbook.Maps.MatrixBeingEditedCopyCodeName)
    
    sMtxName = oMtxEditSheet.Name
    FillMatrixFromTsv oMtxEditSheet, sSpec, sTsv, _
                      Trim$(CStr(vArg(i, ceRNG_SVGIMP_COL_ARGMT_IDFIELD)))
                      
    MsgBox "Matrix '" & sMtxName & "' created and pre-filled for '" & sTarget & "'." & vbCrLf & _
           "Review it, then import it through the usual circuit.", vbInformation
    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "xdevImportSVG.BuildTranslationMatrixForImportedSource", Err.Description, Erl
End Sub

'----------------------------------------------------------
'-- Purpose       : Adds one column per language of the spec ("NAME_EN:EN|...") to the editing copy
'                   and fills the long-label rows, joining the SourceID (unpadded ParentedID) on the
'                   TSV's id field
'-- Prerequisites : none
'-- Invoked       : Me>BuildTranslationMatrixForImportedSource
'-- Args          : wsMtx    - the editing copy
'                   sSpec    - the field:language spec
'                   sTsvPath - the TSV
'                   sIdField - its id field
'----------------------------------------------------------
Private Sub FillMatrixFromTsv(ByVal wsMtx As Worksheet, ByVal sSpec As String, _
                              ByVal sTsvPath As String, ByVal sIdField As String)

    On Error GoTo ErrH:

Dim oIDs As New mxMapIDsHandler
Dim oSrcRd As New mxMapSourceSheet
Dim dctByCode As gpcDictionary
Dim asLines() As String, asHdr() As String, asVals() As String, asPairs() As String, asPair() As String
Dim iIdCol As Long, r As Long, c As Long, p As Long, lMtxLast As Long, iCol As Long
Dim sKey As String, sCode As String

'---- Parses the TSV : dictionary code -> dictionary field -> value
    asLines = Split(Replace(fmodFilesFunctions.ReadFileUtf8(sTsvPath), vbCrLf, vbLf), vbLf)
    asHdr = Split(asLines(0), vbTab)
    iIdCol = -1
    For c = 0 To UBound(asHdr)
        If asHdr(c) = sIdField Then iIdCol = c: Exit For
    Next c
    If iIdCol < 0 Then Err.Raise vbObjectError + 922, "xdevImportSVG.FillMatrixFromTsv", _
        "Field '" & sIdField & "' missing from the TSV " & sTsvPath
    Set dctByCode = New gpcDictionary
    For r = 1 To UBound(asLines)
        If Len(Trim$(asLines(r))) > 0 Then
            asVals = Split(asLines(r), vbTab)
            Dim dctFields As gpcDictionary
            Set dctFields = New gpcDictionary
            For c = 0 To UBound(asVals)
                If c <= UBound(asHdr) Then dctFields(asHdr(c)) = asVals(c)
            Next c
            Set dctByCode(asVals(iIdCol)) = dctFields
        End If
    Next r

'---- One column per field:language pair, header = LCID
    asPairs = Split(sSpec, "|")
    lMtxLast = wsMtx.Cells(wsMtx.Rows.Count, ceRNG_TRNSMX_COL_KEY).End(xlUp).Row
    For p = 0 To UBound(asPairs)
        asPair = Split(asPairs(p), ":")
        iCol = ceRNG_TRNSMX_COL_FIRSTTRANSLATION + p
        wsMtx.Cells(ceRNG_TRNSMX_ROW_HEADER, iCol).Value2 = CStr(ArgLangLCID(asPair(1)))
        '-- text format before writing, for the same reason as CreateTranslationMatrix : a
        '   translated ShortLabel can be numeric, and Excel parses what VBA writes
        wsMtx.Range(wsMtx.Cells(ceRNG_TRNSMX_ROW_FIRSTDATA, iCol), _
                    wsMtx.Cells(lMtxLast, iCol)).NumberFormat = "@"
        For r = ceRNG_TRNSMX_ROW_FIRSTDATA To lMtxLast
            If Val(wsMtx.Cells(r, ceRNG_TRNSMX_COL_TEXTTYPE).Value2) = peOBJ_MAPSRC_TXTTYPE_LONGLABEL Then
                sKey = CStr(wsMtx.Cells(r, ceRNG_TRNSMX_COL_KEY).Value2)
                sCode = oIDs.GetIDSourceIDFromParentedID(sKey)
                If dctByCode.Exists(sCode) Then _
                    wsMtx.Cells(r, iCol).Value2 = dctByCode(sCode)(Trim$(asPair(0)))
            End If
        Next r
    Next p

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "xdevImportSVG.FillMatrixFromTsv", Err.Description, Erl
End Sub

'----------------------------------------------------------
'-- Purpose       : Fills the three group columns (C/D/E) of a groups matrix from a TSV keyed by SourceID.
'-- Prerequisites : the matrix sheet exists and its column A is filled (CreateGroupsMatrixSheet
'                   wrote it from the source's sectors at the declared level)
'-- Invoked       : -
'-- Args          : sTsvPath      - UTF-8 TSV, header row then <SourceID><tab><long><tab><id><tab><short>
'                   sGMtxCodeName - the matrix codename ; defaults to the active sheet
'-- Returns       : the number of sectors assigned
'-- N.B           : the sheet's column A is the authority on order and content. The file is a
'                   lookup : a sector the file ignores stays empty - out of group, never a fault,
'                   exactly as ControlGroupsMatrix reads it - and a file key the sheet ignores is
'                   simply never used. Nothing is aligned by position, so no row can slip
'----------------------------------------------------------
Public Function SeedGroupsMatrixFromTsv( _
    ByVal sTsvPath As String, _
    Optional ByVal sGMtxCodeName As String = vbNullString) As Long

    On Error GoTo ErrH:

Dim oGMtx       As Worksheet
Dim dctRows     As gpcDictionary
Dim asLines()   As String
Dim asCells()   As String
Dim avKeys      As Variant
Dim avOut()     As Variant
Dim sAll        As String, sKey As String
Dim lLast       As Long, lRows As Long, lUnused As Long
Dim i           As Long

'---- 1/ The sheet : active by default, as the other matrix commands do
    If Len(sGMtxCodeName) = 0 Then
        If ActiveSheet Is Nothing Then Exit Function
        sGMtxCodeName = ActiveSheet.CodeName
    End If
    If Not ThisWorkbook.Maps.MapsSheets.IsAGroupsMatrixSheet(sGMtxCodeName) Then _
        Err.Raise vbObjectError + 953, "xdevImportSVG.SeedGroupsMatrixFromTsv", _
            "'" & sGMtxCodeName & "' is not a groups matrix sheet."
    Set oGMtx = ThisWorkbook.Maps.MapsSheets.SetRequiredSheetByCodeName(ActiveWorkbook, sGMtxCodeName)

'---- 2/ The file : SourceID -> the three group cells
    If Len(Dir$(sTsvPath)) = 0 Then _
        Err.Raise vbObjectError + 954, "xdevImportSVG.SeedGroupsMatrixFromTsv", _
            "File not found : [" & sTsvPath & "]"
    sAll = fmodFilesFunctions.ReadFileUtf8(sTsvPath)
    If Len(sAll) = 0 Then _
        Err.Raise vbObjectError + 955, "xdevImportSVG.SeedGroupsMatrixFromTsv", _
            "File is empty : [" & sTsvPath & "]"

    asLines = Split(Replace(sAll, vbCr, vbNullString), vbLf)
    Set dctRows = New gpcDictionary
    dctRows.CompareMode = TextCompare
    For i = LBound(asLines) + 1 To UBound(asLines)          'row 1 is the header
        If Len(Trim$(asLines(i))) > 0 Then
            asCells = Split(asLines(i), vbTab)
            If UBound(asCells) >= 3 Then
                sKey = Trim$(asCells(0))
                If Len(sKey) > 0 And Not dctRows.Exists(sKey) Then _
                    dctRows(sKey) = Array(Trim$(asCells(1)), Trim$(asCells(2)), Trim$(asCells(3)))
            End If
        End If
    Next i

'---- 3/ Column A drives : one lookup per row, no positional pairing anywhere
    lLast = oGMtx.Cells(oGMtx.Rows.Count, clGMTX_COL_SOURCEID).End(xlUp).Row
    If lLast < clGMTX_ROW_FIRSTDATA Then _
        Err.Raise vbObjectError + 956, "xdevImportSVG.SeedGroupsMatrixFromTsv", _
            "The matrix holds no sector in column A : create it before seeding it."

    lRows = lLast - clGMTX_ROW_FIRSTDATA + 1
    avKeys = oGMtx.Range(oGMtx.Cells(clGMTX_ROW_FIRSTDATA, clGMTX_COL_SOURCEID), _
                         oGMtx.Cells(lLast, clGMTX_COL_SOURCEID)).Value2
    ReDim avOut(1 To lRows, 1 To 3)

    For i = 1 To lRows
        sKey = Trim$(CStr(avKeys(i, 1) & vbNullString))
        If dctRows.Exists(sKey) Then
            avOut(i, 1) = dctRows(sKey)(1)                  'C GroupID
            avOut(i, 2) = dctRows(sKey)(0)                  'D long label
            avOut(i, 3) = dctRows(sKey)(2)                  'E short label
            SeedGroupsMatrixFromTsv = SeedGroupsMatrixFromTsv + 1
        End If
    Next i

'---- 4/ One write, three columns wide
    Application.ScreenUpdating = False
    oGMtx.Range(oGMtx.Cells(clGMTX_ROW_FIRSTDATA, clGMTX_COL_GRPID), _
                oGMtx.Cells(lLast, clGMTX_COL_GRPSHORTLBL)).Value = avOut
    Application.ScreenUpdating = True

'---- 5/ A file that matches Nothing is the wrong file, and silence would hide it
    If SeedGroupsMatrixFromTsv = 0 Then _
        Err.Raise vbObjectError + 957, "xdevImportSVG.SeedGroupsMatrixFromTsv", _
            "Not one of the " & lRows & " sectors of '" & sGMtxCodeName & "' appears in [" & _
            sTsvPath & "]. Wrong file, or a file keyed on another code space."

    lUnused = dctRows.Count - SeedGroupsMatrixFromTsv
    MsgBox "Matrix '" & sGMtxCodeName & "' :" & vbNewLine & vbNewLine & _
           SeedGroupsMatrixFromTsv & " sectors out of " & lRows & " assigned" & vbNewLine & _
           (lRows - SeedGroupsMatrixFromTsv) & " out of group" & vbNewLine & _
           IIf(lUnused > 0, lUnused & " file keys unused", "all keys used"), _
           vbInformation

    Exit Function

ErrH:
    Application.ScreenUpdating = True
    fmodErrors_RaiseError Err.Number, Err.Source, "xdevImportSVG.SeedGroupsMatrixFromTsv", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : (Re)creates a blank target sheet and activates it - an existing one is deleted,
'                   so nothing is left over
'-- Prerequisites : the name is not the arg sheet one - raises otherwise
'-- Invoked       : -
'-- Args          : sName - the sheet name
'----------------------------------------------------------
Private Sub ArgTargetActivate(ByVal sName As String)
    If StrComp(sName, csARG_SHEET, vbTextCompare) = 0 Then _
        Err.Raise vbObjectError + 944, "xdevImportSVG.ArgTargetActivate", _
            "The target sheet cannot be named '" & csARG_SHEET & "'."
    Dim ws As Worksheet
    On Error Resume Next
    Set ws = ActiveWorkbook.Worksheets(sName)
    On Error GoTo 0
    If Not ws Is Nothing Then
        Application.DisplayAlerts = False
        ws.Delete
        Application.DisplayAlerts = True
    End If
    Set ws = ActiveWorkbook.Worksheets.Add
    ws.Name = sName
    ws.Activate
End Sub

'----------------------------------------------------------
'-- Purpose       : Checks a target sheet name against the naming grammar S_<FOURN>_<CONT>_<TERR>_<PROJ>
'                   and against the reference data : FOURN is a geometry provider of Maps_Providers
'                   followed by its edition digits, CONT is the level tokens of the declared code spaces
'-- Prerequisites : the reference library is loaded
'-- Invoked       : Me>BuildSourcesFromArgSheet
'-- Args          : sName       - the target sheet name
'                   sCodeSpaces - the CodeSpaces column, "1=<space>|2=<space>"
'-- N.B           : raises on the first breach, before anything is built ; CONT is never typed freely,
'                   it is read from the code spaces the row declares
'----------------------------------------------------------
Private Sub CheckSourceSheetName(ByVal sName As String, ByVal sCodeSpaces As String)

    On Error GoTo ErrH:

Dim asTokens()  As String
Dim asPairs()   As String
Dim asPair()    As String
Dim sProvider   As String
Dim sRoles      As String
Dim sSpace      As String
Dim sToken      As String
Dim sExpected   As String
Dim sSep        As String
Dim sWhy        As String
Dim i           As Long

'---- structure
    asTokens = Split(sName, "_")
    If Len(sName) > ciSHEET_NAME_MAXLEN Then
        sWhy = "it is longer than " & ciSHEET_NAME_MAXLEN & " characters"
    ElseIf UBound(asTokens) <> ciSRCNAME_TOKENS - 1 Then
        sWhy = "it does not have the " & ciSRCNAME_TOKENS & " tokens S_<FOURN>_<CONT>_<TERR>_<PROJ>"
    ElseIf asTokens(0) <> csSRCNAME_KIND Then
        sWhy = "it does not start with " & csSRCNAME_KIND & "_"
    ElseIf Not asTokens(3) Like "[A-Z][A-Z][A-Z]" Then
        sWhy = "its territory '" & asTokens(3) & "' is not three capital letters"
    ElseIf Len(asTokens(4)) = 0 Or asTokens(4) Like "*[!A-Z0-9-]*" Then
        sWhy = "its projection '" & asTokens(4) & "' is empty or holds other than capitals, digits and -"
    ElseIf Len(Trim$(sCodeSpaces)) = 0 Then
        sWhy = "the row declares no code space, so its content cannot be checked"
    End If
    If Len(sWhy) > 0 Then GoTo Refused:

'---- FOURN : a geometry provider code, then the edition digits (scale or year)
    sSep = ThisWorkbook.PROJECTFIELDSPLITTER
    sProvider = asTokens(1)
    Do While Len(sProvider) > 0
        If Not Right$(sProvider, 1) Like "#" Then Exit Do
        sProvider = Left$(sProvider, Len(sProvider) - 1)
    Loop
    sRoles = RefValue(csREF_PROVIDERS, csREF_HDR_PROVIDERCODE, sProvider, csREF_HDR_ROLES)
    If InStr(1, sSep & sRoles & sSep, sSep & csREF_ROLE_GEOMETRY & sSep) = 0 Then
        sWhy = "'" & sProvider & "' is not a geometry provider of Maps_Providers"
        GoTo Refused:
    End If

'---- CONT : the level tokens of the declared code spaces, in declaration order
    asPairs = Split(sCodeSpaces, sSep)
    For i = LBound(asPairs) To UBound(asPairs)
        If Len(Trim$(asPairs(i))) > 0 Then
            asPair = Split(asPairs(i), ThisWorkbook.PROJECTPAIRSPLITTER)
            sSpace = UCase$(Trim$(asPair(UBound(asPair))))
            sToken = RefValue(csREF_CODESPACES, csREF_HDR_CODESPACE, sSpace, csREF_HDR_LEVELTOKEN)
            If Len(sToken) = 0 Then
                sWhy = "code space '" & sSpace & "' has no Level Token in Maps_CodeSpaces"
                GoTo Refused:
            End If
            sExpected = sExpected & sToken
        End If
    Next i
    If asTokens(2) <> sExpected Then
        sWhy = "its content '" & asTokens(2) & "' should be '" & sExpected & "', the level tokens of its code spaces"
        GoTo Refused:
    End If

    Exit Sub

Refused:
    Err.Raise vbObjectError + 947, "xdevImportSVG.CheckSourceSheetName", _
        "Target sheet '" & sName & "' breaks the naming rule : " & sWhy & "."

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "xdevImportSVG.CheckSourceSheetName", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : One value of a reference sheet, looked up by key in a column found by its header
'-- Prerequisites : the reference library is loaded ; the sheet's headers are in its first used row
'-- Invoked       : Me>CheckSourceSheetName
'-- Args          : sSheetCodeName - codename of the reference sheet
'                   sKeyHeader     - header of the key column
'                   sKey           - the key, compared case-insensitively
'                   sValueHeader   - header of the value column
'-- Returns       : the value, trimmed ; "" when the key is absent
'-- N.B           : a missing header raises : a renamed column must not read as an empty value
'----------------------------------------------------------
Private Function RefValue( _
        ByVal sSheetCodeName As String, _
        ByVal sKeyHeader As String, _
        ByVal sKey As String, _
        ByVal sValueHeader As String) As String

    On Error GoTo ErrH:

Dim ws      As Worksheet
Dim av      As Variant
Dim lKey    As Long
Dim lValue  As Long
Dim i       As Long
Dim j       As Long

    Set ws = ThisWorkbook.Maps.MapsLibraries.RequiredSheetByCodeName(sSheetCodeName, peOBJ_MXTPES_LIBROLE_REFERENCE)
    av = ws.UsedRange.Value2
    For j = LBound(av, 2) To UBound(av, 2)
        If Trim$(CStr(av(LBound(av, 1), j))) = sKeyHeader Then lKey = j
        If Trim$(CStr(av(LBound(av, 1), j))) = sValueHeader Then lValue = j
    Next j
    If lKey = 0 Then Err.Raise vbObjectError + 948, "xdevImportSVG.RefValue", _
        "Sheet " & sSheetCodeName & " has no column '" & sKeyHeader & "'."
    If lValue = 0 Then Err.Raise vbObjectError + 948, "xdevImportSVG.RefValue", _
        "Sheet " & sSheetCodeName & " has no column '" & sValueHeader & "'."

    For i = LBound(av, 1) + 1 To UBound(av, 1)
        If UCase$(Trim$(CStr(av(i, lKey)))) = UCase$(sKey) Then
            RefValue = Trim$(CStr(av(i, lValue)))
            Exit Function
        End If
    Next i

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "xdevImportSVG.RefValue", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : The geodata root, the folder the arg sheet's paths start from : the MAPEXLSM_GEODATA
'                   environment variable when set, else the first folder holding "2. Raw geodata sources",
'                   or a "_geodata" folder that holds it, walking up from the arg workbook's folder
'-- Prerequisites : none
'-- Invoked       : Me>BuildSourcesFromArgSheet
'-- Args          : sStartDir - the folder of the workbook holding the arg sheet ; empty when unsaved
'-- Returns       : the root, separator included
'-- N.B           : twin of dist/scripts/geodata/_common/paths.py>_find_geodata : the Python chains and this
'                   import must read the same folders. A root that cannot be found raises : it is never guessed
'----------------------------------------------------------
Private Function GeodataRoot(ByVal sStartDir As String) As String

    On Error GoTo ErrH:

Dim oFso    As Object
Dim sEnv    As String
Dim sDir    As String
Dim sParent As String
Dim vCand   As Variant

    Set oFso = CreateObject("Scripting.FileSystemObject")

'---- the environment variable wins, and must name a real root
    sEnv = Environ$(csGEODATA_ENV)
    If Len(sEnv) > 0 Then
        If Not oFso.FolderExists(oFso.BuildPath(sEnv, csGEODATA_RAW)) Then Err.Raise vbObjectError + 924, _
            "xdevImportSVG.GeodataRoot", csGEODATA_ENV & " = " & sEnv & " holds no '" & csGEODATA_RAW & "' folder."
        GeodataRoot = oFso.GetAbsolutePathName(sEnv) & Application.PathSeparator
        Exit Function
    End If

'---- else walk up from the arg workbook
    If Len(sStartDir) = 0 Then Err.Raise vbObjectError + 949, "xdevImportSVG.GeodataRoot", _
        "Save the workbook holding '" & csARG_SHEET & "' first, or set " & csGEODATA_ENV & " : the geodata root is " & _
        "looked for from its folder."
    sDir = sStartDir
    Do
        For Each vCand In Array(sDir, oFso.BuildPath(sDir, csGEODATA_DIR))
            If oFso.FolderExists(oFso.BuildPath(CStr(vCand), csGEODATA_RAW)) Then
                GeodataRoot = CStr(vCand) & Application.PathSeparator
                Exit Function
            End If
        Next vCand
        sParent = oFso.GetParentFolderName(sDir)
        If Len(sParent) = 0 Then Err.Raise vbObjectError + 924, "xdevImportSVG.GeodataRoot", _
            "No geodata root above " & sStartDir & " : no folder holds '" & csGEODATA_RAW & "'. Set " & csGEODATA_ENV & "."
        sDir = sParent
    Loop

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "xdevImportSVG.GeodataRoot", Err.Description, Erl

End Function

Private Function ArgBool(ByVal v As Variant) As Boolean
    Dim s As String
    s = LCase$(Trim$(CStr(v)))
    ArgBool = (s = "x" Or s = "1" Or s = "true" Or s = "vrai" Or s = "oui" Or s = "yes")
End Function

'----------------------------------------------------------
'-- Purpose       : A date typed into the arg sheet arrives through .Value2 as an Excel serial : it
'                   is returned as ISO yyyy-mm-dd ; any other text is returned as is
'-- Prerequisites : none
'-- Invoked       : Me>BuildSourcesFromArgSheet
'-- Args          : v - the cell value
'-- Returns       : the text
'----------------------------------------------------------
Private Function ArgDateStr(ByVal v As Variant) As String
    If IsNumeric(v) And Len(Trim$(CStr(v))) > 0 Then
        On Error Resume Next
        ArgDateStr = Format$(CDate(v), "yyyy-mm-dd")
        On Error GoTo 0
        If Len(ArgDateStr) > 0 Then Exit Function
    End If
    ArgDateStr = Trim$(CStr(v))
End Function

'----------------------------------------------------------
'-- Purpose       : The LCID of a short language code - the project's restricted set, to extend here
'                   when needed
'-- Prerequisites : none
'-- Invoked       : Me>BuildSourcesFromArgSheet, >FillMatrixFromTsv
'-- Args          : sCode - the short code
'-- Returns       : the LCID ; raises for an unknown code
'----------------------------------------------------------
Public Function ArgLangLCID(ByVal sCode As String) As Long
    Select Case UCase$(Trim$(sCode))
        Case "FR": ArgLangLCID = 1036
        Case "EN": ArgLangLCID = 1033
        Case "DE": ArgLangLCID = 1031
        Case "ES": ArgLangLCID = 3082
        Case "IT": ArgLangLCID = 1040
        Case "PT": ArgLangLCID = 2070
        Case "NL": ArgLangLCID = 1043
        Case Else
            Err.Raise vbObjectError + 920, "xdevImportSVG.ArgLangLCID", _
                "Unlisted language code : '" & sCode & "' (complete the ArgLangLCID table)"
    End Select
End Function

'----------------------------------------------------------
'-- Purpose       : The Excel paper size of an arg Paper value : A3, else A4
'-- Prerequisites : none
'-- Invoked       : Me>BuildSourcesFromArgSheet
'-- Args          : sPaper - the value
'-- Returns       : the paper size
'----------------------------------------------------------
Private Function ArgPaperSize(ByVal sPaper As String) As XlPaperSize
    Select Case UCase$(Trim$(sPaper))
        Case "A3": ArgPaperSize = xlPaperA3
        Case Else: ArgPaperSize = xlPaperA4       'default A4
    End Select
End Function

Private Function ArgOrientation(ByVal sOrient As String) As XlPageOrientation
    If UCase$(Trim$(sOrient)) = "L" Then ArgOrientation = xlLandscape Else ArgOrientation = xlPortrait
End Function

