VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "mxMapsSheets"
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

'--------------------------------------
'
' Class name    : mxMapsSheets
' Hierarchy     : ThisWorkbook > mxMaps > mxMapsSheets
' Purpose       : single authority for map-sheet identity : sheet type <-> codename prefix,
'                 unique codename generation, codename<->name resolution, companion derivation
'                 (MapS->MapT, Grps->GrpT). Phase 1 of the "sheet lifecycle" seam ; creation,
'                 companion and identity-preserving import come in later phases.
' Depends on    : mxMaps
'
'--------------------------------------


'--------------------------------------
' Enumerations
'--------------------------------------
' Public Enum peOBJ_MTYPES_SHTTYPES                                                     : maps sheets types
'--------------------------------------

'--------------------------------------
' Properties
'--------------------------------------
' LocalizedStringsSheet                 Worksheet                           Read-Only   : the add-in "LocalizedStrings" sheet (by codename)
' SourceTemplateSheet                   Worksheet                           Read-Only   : the map-source template sheet
'--------------------------------------

'--------------------------------------
' Methods
'--------------------------------------
' === Identity & codename mapping ===
' Public  GetSheetCodeNamePrefixFromSheetType(ByVal eSheetType As peOBJ_MTYPES_SHTTYPES) _
'                                                                             As String : sheet type -> codename prefix
' Public  GetSheetNameFromCodeName      (ByRef oWbk As Workbook, _
'                                        ByVal sShtCodeName As String) As String        : codename -> visible sheet name
' Public  GetSheetCodeNameFromName      (ByRef oWbk As Workbook, _
'                                        ByVal sSheetName As String) As String          : visible sheet name -> codename
'
' === Type predicates ===
' Public  IsAMapeXlsmSheet              (ByVal sSheetCodeName As String) As Boolean     : True if the codename is any MapeXlsm sheet
' Public  IsAMapSourceSheet             (ByVal sSheetCodeName As String) As Boolean     : True if a map source sheet
' Public  IsAMapSheet                   (ByVal sSheetCodeName As String) As Boolean     : True if a drawn map sheet
' Public  IsAMapTranslationSheet        (ByVal sSheetCodeName As String) As Boolean     : True if a map translation sheet
' Public  IsADataSheet                  (ByVal sSheetCodeName As String) As Boolean     : True if a data sheet
' Public  IsAGroupsMatrixSheet          (ByVal sSheetCodeName As String) As Boolean     : True if a groups matrix (flat authoring table)
' Public  IsAGroupsListSheet            (ByVal sSheetCodeName As String) As Boolean     : True if a groups list sheet
' Public  IsACodeListSheet              (ByVal sSheetCodeName As String) As Boolean     : True if a code list sheet
' Public  IsAGroupsTranslationSheet     (ByVal sSheetCodeName As String) As Boolean     : True if a groups translation sheet
' Public  IsAProcessedMapSourceSheet    (ByVal oSheet As Worksheet) As Boolean          : True if a not-yet-imported map source
' Public  IsATemplateSheet              (ByRef oSheet As Object) As Boolean             : True if an add-in template (serial "0000" in ThisWorkbook)
' Public  IsSheetOfType                 (ByVal sCodeName As String, _
'                                        ByVal eSheetType As peOBJ_MTYPES_SHTTYPES) _
'                                                                            As Boolean : generic dispatcher over the IsA* predicates
'
' === Resolution & existence ===
' Public  SetSheet                      (ByRef oWbk As Workbook, _
'                                        ByVal vNameOrIndex As Variant) As Worksheet    : worksheet by visible name or index (choke point)
' Public  SetSheetByCodeName            (ByRef oWbk As Workbook, _
'                                        ByVal sShtCodeName As String) As Worksheet     : worksheet by codename, or Nothing (tolerant)
' Public  SetRequiredSheetByCodeName    (ByRef oWbk As Workbook, _
'                                        ByVal sShtCodeName As String) As Worksheet     : worksheet by codename ; fail-loud if absent
' Public  SheetExistsByCodeName         (ByRef oWbk As Workbook, _
'                                        ByVal sShtCodeName As String) As Boolean       : True if a sheet with that codename exists
' Public  SheetExistsByName             (ByRef oWbk As Workbook, _
'                                        ByVal sSheetName As String) As Boolean         : True if a sheet with that visible name exists
' Public  SheetsOfType                  (ByVal eSheetType As peOBJ_MTYPES_SHTTYPES, _
'                                        Optional ByRef oWbk As Workbook, _
'                                        Optional ByVal sExcludeCodeName _
'                                               As String = vbNullString) As Collection : worksheets of a type (templates excluded)
' Public  TemplateSheet                 (ByVal eSheetType As peOBJ_MTYPES_SHTTYPES)
'                                                                          As Worksheet : the type's template sheet (prefix & "000")
'
' === Lifecycle (create / copy / move / delete / content) ===
' Public  SetNewSheet                   (Optional ByRef oWbk As Workbook, _
'                                        Optional ByRef oAfter As Object, _
'                                        Optional ByVal eSheetType _
'                                           As peOBJ_MTYPES_SHTTYPES _
'                                            = peOBJ_MTYPES_SHTTYPE_STANDARDXL)
'                                                                          As Worksheet : creates a sheet (blank event-guarded, or template copy)
' Public  CopySheetTo                   (ByRef oSource As Object, _
'                                        ByRef oDestWbk As Workbook, _
'                                        Optional ByRef oAfter As Object)               : copies a sheet into oDestWbk, event-guarded
' Private IsHiddenBehindItsWindow       (ByRef oWbk As Workbook) As Boolean             : True when the workbook is hidden behind its only window
' Public  SaveAddIn                     ()                                              : saves the add-in ; IsAddin reasserted, write failure reported
' Public  DeleteSheet                   (ByRef oSheet As Object, _
'                                        Optional ByVal bSilent As Boolean = True) _
'                                                                            As Boolean : deletes a sheet, alert-silenced by default
' Public  ReplaceSheetContents          (ByRef oTarget As Object, _
'                                        ByRef oSource As Object)                       : replaces a sheet's content, keeping its identity
'
' === Protection ===
' Public  UnprotectSheet                (ByRef oSheet As Worksheet)                     : lifts a sheet's protection and takes its credits notice off
' Public  AddMapDisclaimer              (ByRef oSheet As Worksheet)                     : puts the credits notice on a map sheet (idempotent)
' Private RemoveMapDisclaimer           (ByRef oSheet As Worksheet)                     : takes the credits notice off, when there is one
' Private MapDisclaimerOf               (ByVal oSheet As Worksheet) As Shape            : the sheet's credits notice, or Nothing (tolerant)
'--------------------------------------'--------------------------------------

Option Explicit

'----- Class constants
'-- Sheet CodeName prefixes
Private Const ciPREFIX_CODENAME_LEN                 As Integer = 4      'every MapeXlsm sheet codename prefix is 4 chars
Private Const csPREFIX_CODENAME_MAPSRCSHEET         As String = "MapS"  'Map source sheet CodeName prefix
Private Const csPREFIX_CODENAME_MAPSRCTRANSLATSHEET As String = "MapT"  'Map translation sheet CodeName prefix
Private Const csPREFIX_CODENAME_MAPDRAWNSHEET       As String = "MapD"  'Drawn map sheet CodeName prefix
Private Const csPREFIX_CODENAME_DATASHEET           As String = "Data"  'Data source sheet CodeName prefix
Private Const csPREFIX_CODENAME_GRPSSHEET           As String = "Grps"  'Groups list sheet CodeName prefix
Private Const csPREFIX_CODENAME_GRPSTRANSLATSHEET   As String = "GrpT"  'Groups list translation sheet CodeName prefix
Private Const csPREFIX_CODENAME_GRPSMATRIXSHEET     As String = "GMtx"  'Groups matrix (flat authoring table) CodeName prefix
Private Const csPREFIX_CODENAME_CODELISTSHEET       As String = "Code"  'Code list (the valid codes of a code space) CodeName prefix
'-- Sheet template serial number
Private Const csTEMPLATE_SERIAL                     As String = "0000"  'reserved serial of the add-in template sheets
'-- Add-in codename singleton sheets
Private Const csCODENAME_LOCSTRINGS                 As String = "LocalizedStrings"
'-- The credits notice a protected map sheet carries
Private Const csDISCLAIMER_SHAPENAME                As String = "mxDisclaimer"

'----------------------------------------------------------
' Public enumerations
'----------------------------------------------------------

' Maps sheets types
Public Enum peOBJ_MTYPES_SHTTYPES
    peOBJ_MTYPES_SHTTYPE_STANDARDXL
    peOBJ_MTYPES_SHTTYPE_MAP
    peOBJ_MTYPES_SHTTYPE_DATA
    peOBJ_MTYPES_SHTTYPE_MAPSOURCE
    peOBJ_MTYPES_SHTTYPE_MAPSOURCETRANSLATION
    peOBJ_MTYPES_SHTTYPE_GROUPS
    peOBJ_MTYPES_SHTTYPE_GROUPSTRANSLATION
    peOBJ_MTYPES_SHTTYPE_GROUPSMATRIX
    peOBJ_MTYPES_SHTTYPE_CODELIST
End Enum


'----------------------------------------------------------
' Properties
'----------------------------------------------------------

''''''''''''''
' LocalizedStringsSheet
''''''''''''''
Public Property Get LocalizedStringsSheet() As Worksheet
    Set LocalizedStringsSheet = SetRequiredSheetByCodeName(ThisWorkbook, csCODENAME_LOCSTRINGS)
End Property

''''''''''''''
' SourceTemplateSheet
''''''''''''''
Public Property Get SourceTemplateSheet() As Worksheet
    Set SourceTemplateSheet = TemplateSheet(peOBJ_MTYPES_SHTTYPE_MAPSOURCE)
End Property


'----------------------------------------------------------
' Methods
'----------------------------------------------------------


'--------------------------
' Identity & codename mapping
'--------------------------

'----------------------------------------------------------
'-- Purpose       : Sheet type -> codename prefix (single source of truth).
'-- Prerequisites : none
'-- Invoked       : Me>TemplateSheet
'-- Args          : eSheetType - sheet type
'-- Returns       : the 4-char codename prefix for that type
'----------------------------------------------------------
Public Function GetSheetCodeNamePrefixFromSheetType(ByVal eSheetType As peOBJ_MTYPES_SHTTYPES) As String

    Select Case eSheetType
        Case peOBJ_MTYPES_SHTTYPE_MAP
            GetSheetCodeNamePrefixFromSheetType = csPREFIX_CODENAME_MAPDRAWNSHEET
        Case peOBJ_MTYPES_SHTTYPE_MAPSOURCE
            GetSheetCodeNamePrefixFromSheetType = csPREFIX_CODENAME_MAPSRCSHEET
        Case peOBJ_MTYPES_SHTTYPE_MAPSOURCETRANSLATION
            GetSheetCodeNamePrefixFromSheetType = csPREFIX_CODENAME_MAPSRCTRANSLATSHEET
        Case peOBJ_MTYPES_SHTTYPE_DATA
            GetSheetCodeNamePrefixFromSheetType = csPREFIX_CODENAME_DATASHEET
        Case peOBJ_MTYPES_SHTTYPE_GROUPS
            GetSheetCodeNamePrefixFromSheetType = csPREFIX_CODENAME_GRPSSHEET
        Case peOBJ_MTYPES_SHTTYPE_GROUPSTRANSLATION
            GetSheetCodeNamePrefixFromSheetType = csPREFIX_CODENAME_GRPSTRANSLATSHEET
        Case peOBJ_MTYPES_SHTTYPE_GROUPSMATRIX
            GetSheetCodeNamePrefixFromSheetType = csPREFIX_CODENAME_GRPSMATRIXSHEET
        Case peOBJ_MTYPES_SHTTYPE_CODELIST
            GetSheetCodeNamePrefixFromSheetType = csPREFIX_CODENAME_CODELISTSHEET
    End Select

End Function

'----------------------------------------------------------
'-- Purpose       : Codename -> visible sheet name, in the given workbook.
'-- Prerequisites : the sheet exists (fail-loud through SetRequiredSheetByCodeName).
'-- Invoked       : mxGeoCodedShapes>GetObjectsCoordinatesSheetName, >IsValidGeocodedSource ;
'                   mxMap>DataSheetName, >SheetName ; mxUfCtrlEventsHDataChoice>DSrcSht ;
'                   ufFormatting2>GeocodingButtonVisibility
'-- Args          : oWbk         - workbook to search
'                   sShtCodeName - sheet codename
'-- Returns       : the visible sheet name
'----------------------------------------------------------
Public Function GetSheetNameFromCodeName( _
    ByRef oWbk As Workbook, _
    ByVal sShtCodeName As String) As String

    On Error GoTo ErrH:

    GetSheetNameFromCodeName = SetRequiredSheetByCodeName(oWbk, sShtCodeName).Name
    
    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsSheets.GetSheetNameFromCodeName", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Visible sheet name -> codename, in the given workbook.
'-- Prerequisites : the named sheet exists in oWbk.
'-- Invoked       : mxUfCtrlEventsHDataChoice>DSrcSht
'-- Args          : oWbk       - workbook to search
'                   sSheetName - visible sheet name
'-- Returns       : the sheet codename
'----------------------------------------------------------
Public Function GetSheetCodeNameFromName( _
    ByRef oWbk As Workbook, _
    ByVal sSheetName As String) As String

    On Error GoTo ErrH:

    GetSheetCodeNameFromName = Me.SetSheet(oWbk, sSheetName).CodeName

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsSheets.GetSheetCodeNameFromName", Err.Description, Erl

End Function


'--------------------------
' Type predicates
'--------------------------

'----------------------------------------------------------
'-- Purpose       : True if the codename is any of the MapeXlsm sheet types.
'-- Prerequisites : none
'-- Invoked       : Me>IsATemplateSheet, >IsSheetOfType ; mmodCustomMenus>RCbCustomizedDelete ;
'                   mmodCustomRibbon>RCbGetVisible ; xdevI18nFunctions>xdevAuditFormI18nKeys
'-- Args          : sSheetCodeName - sheet codename to test
'-- Returns       : True if the codename is a MapeXlsm sheet
'----------------------------------------------------------
Public Function IsAMapeXlsmSheet(ByVal sSheetCodeName As String) As Boolean

    On Error GoTo ErrH:
    
    IsAMapeXlsmSheet = _
        IsAMapSourceSheet(sSheetCodeName) _
        Or IsAMapSheet(sSheetCodeName) _
        Or IsAMapTranslationSheet(sSheetCodeName) _
        Or IsADataSheet(sSheetCodeName) _
        Or IsAGroupsListSheet(sSheetCodeName) _
        Or IsAGroupsMatrixSheet(sSheetCodeName) _
        Or IsAGroupsTranslationSheet(sSheetCodeName) _
        Or IsACodeListSheet(sSheetCodeName)
        
    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsSheets.IsAMapeXlsmSheet", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : True if the codename is a map source sheet
'-- Prerequisites : none
'-- Invoked       : Me>IsAMapeXlsmSheet, >IsAProcessedMapSourceSheet, >IsSheetOfType ;
'                   mmodCustomMenus>RCbCustomizedDelete ;
'                   mmodCustomRibbon>RCbNewMapSourceGetVisible, >RCbHandleMapSourcesGetVisible ;
'                   mxAppEventsManager>coAppEvent_SheetActivate, >coAppEvent_WorkbookActivate
'-- Args          : sSheetCodeName - sheet codename to test
'-- Returns       : True if the codename matches
'----------------------------------------------------------
Public Function IsAMapSourceSheet(ByVal sSheetCodeName As String) As Boolean
    On Error GoTo ErrH:
    IsAMapSourceSheet = (sSheetCodeName Like csPREFIX_CODENAME_MAPSRCSHEET & "*")
    Exit Function
ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsSheets.IsAMapSourceSheet", Err.Description, Erl
End Function

'----------------------------------------------------------
'-- Purpose       : True if the codename is a drawn map sheet
'-- Prerequisites : none
'-- Invoked       : Me>IsAMapeXlsmSheet, >IsSheetOfType ;
'                   mmodCustomMenus>RCbCustomizedChangeChartType, >RCbCustomizedDelete ;
'                   mmodCustomRibbon (5 procedures) ; mxAppEventsManager (3 procedures) ; mxMaps (4
'                   procedures) ; mxMapShapesEventsWatch>coCmdBrs_OnUpdate
'-- Args          : sSheetCodeName - sheet codename to test
'-- Returns       : True if the codename matches
'----------------------------------------------------------
Public Function IsAMapSheet(ByVal sSheetCodeName As String) As Boolean
    
    On Error GoTo ErrH:
    IsAMapSheet = (sSheetCodeName Like csPREFIX_CODENAME_MAPDRAWNSHEET & "*")
    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsSheets.IsAMapSheet", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : True if the codename is a map translation sheet.
'-- Prerequisites : none
'-- Invoked       : Me>IsAMapeXlsmSheet, >IsSheetOfType ; mmodCustomMenus>RCbCustomizedDelete ;
'                   mxMapsTranslationAuthoring>DiscardTranslationMatrix
'-- Args          : sSheetCodeName - sheet codename to test
'-- Returns       : True if the codename matches
'----------------------------------------------------------
Public Function IsAMapTranslationSheet(ByVal sSheetCodeName As String) As Boolean
    On Error GoTo ErrH:
    IsAMapTranslationSheet = (sSheetCodeName Like csPREFIX_CODENAME_MAPSRCTRANSLATSHEET & "*")
    Exit Function
ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsSheets.IsAMapTranslationSheet", Err.Description, Erl
End Function

'----------------------------------------------------------
'-- Purpose       : True if the codename is a data sheet.
'-- Prerequisites : none
'-- Invoked       : Me>IsAMapeXlsmSheet, >IsSheetOfType ; mmodCustomMenus>RCbCustomizedDelete
'-- Args          : sSheetCodeName - sheet codename to test
'-- Returns       : True if the codename matches
'----------------------------------------------------------
Public Function IsADataSheet(ByVal sSheetCodeName As String) As Boolean
    On Error GoTo ErrH:
    IsADataSheet = (sSheetCodeName Like csPREFIX_CODENAME_DATASHEET & "*")
    Exit Function
ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsSheets.IsADataSheet", Err.Description, Erl
End Function

'----------------------------------------------------------
'-- Purpose       : True if the codename is a groups matrix sheet - the flat table a user fills
'                   to author a groups list, not the list itself
'-- Prerequisites : none
'-- Invoked       : Me>IsAMapeXlsmSheet, >IsSheetOfType ; mmodCustomMenus>RCbCustomizedDelete ;
'                   mmodCustomRibbon>RCbNewGroupsListGetVisible, >RCbHandleGroupsListsGetVisible ;
'                   mxMapsGroupsListSheet>ControlGroupsMatrix, >PickGroupsTaxonomyNode ;
'                   xdevMapshaper>SeedGroupsMatrixFromTsv
'-- Args          : sSheetCodeName - the codename
'-- Returns       : Boolean
'----------------------------------------------------------
Public Function IsAGroupsMatrixSheet(ByVal sSheetCodeName As String) As Boolean

    On Error GoTo ErrH:

    IsAGroupsMatrixSheet = (sSheetCodeName Like csPREFIX_CODENAME_GRPSMATRIXSHEET & "*")

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsSheets.IsAGroupsMatrixSheet", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : True if the codename is a groups list sheet.
'-- Prerequisites : none
'-- Invoked       : Me>IsAGroupsListWorkingCopy, >IsAMapeXlsmSheet, >IsSheetOfType ;
'                   mmodCustomMenus>RCbCustomizedDelete ; mxMapsGroupsListSheet>ControlGroupsList,
'                   >PickGroupsTaxonomyNode, >SaveGroupsListCopy ;
'                   mxMapsTranslationAuthoring>DeriveTranslationMatrix
'-- Args          : sSheetCodeName - sheet codename to test
'-- Returns       : True if the codename matches
'----------------------------------------------------------
Public Function IsAGroupsListSheet(ByVal sSheetCodeName As String) As Boolean
    
    On Error GoTo ErrH:
    
    IsAGroupsListSheet = (sSheetCodeName Like csPREFIX_CODENAME_GRPSSHEET & "*")
    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsSheets.IsAGroupsListSheet", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : True if the codename is a code list sheet.
'-- Prerequisites : none
'-- Invoked       : Me>IsAMapeXlsmSheet, >IsSheetOfType
'-- Args          : sSheetCodeName - sheet codename to test
'-- Returns       : True if the codename matches
'----------------------------------------------------------
Public Function IsACodeListSheet(ByVal sSheetCodeName As String) As Boolean

    On Error GoTo ErrH:

    IsACodeListSheet = (sSheetCodeName Like csPREFIX_CODENAME_CODELISTSHEET & "*")
    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsSheets.IsACodeListSheet", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : True if the codename is a groups translation sheet.
'-- Prerequisites : none
'-- Invoked       : Me>IsSheetOfType
'-- Args          : sSheetCodeName - sheet codename to test
'-- Returns       : True if the codename matches
'----------------------------------------------------------
Public Function IsAGroupsTranslationSheet(ByVal sSheetCodeName As String) As Boolean
    
    On Error GoTo ErrH:
    
    IsAGroupsTranslationSheet = (sSheetCodeName Like csPREFIX_CODENAME_GRPSTRANSLATSHEET & "*")
    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsSheets.IsAGroupsTranslationSheet", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : True when the sheet is a map source working copy - one not yet imported
'-- Prerequisites : none
'-- Invoked       : mmodCustomMenus>RCbCustomizedDelete ;
'                   mmodCustomRibbon>RCbControlMapSourceGetEnabled, >RCbNewMapSourceGetVisible,
'                   >RCbImportSvgToSourceGetEnabled, >RCbRibbonOnLoad ;
'                   mxAppEventsManager>coAppEvent_SheetActivate, >coAppEvent_WorkbookActivate
'-- Args          : oSheet - the sheet to test, not its codename
'-- Returns       : True for a draft, False for a registered source
'-- N.B           : takes the sheet, not its codename, which is unique inside one workbook only. A
'                   registered source lives in a library, a working copy in the user's workbook ; the
'                   add-in's own MapS* sheets are excluded
'----------------------------------------------------------
Public Function IsAProcessedMapSourceSheet(ByRef oSheet As Worksheet) As Boolean
    
    On Error GoTo ErrH:
    
    If oSheet Is Nothing Then Exit Function
    If Not IsAMapSourceSheet(oSheet.CodeName) Then Exit Function
    If oSheet.Parent Is ThisWorkbook Then Exit Function

    IsAProcessedMapSourceSheet = ThisWorkbook.Maps.MapsLibraries.LibraryOfSheet(oSheet) Is Nothing

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsSheets.IsAProcessedMapSourceSheet", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : True when the sheet is the working copy of a groups list - one being modified, not yet
'                   saved (workflow 5.3)
'-- Prerequisites : none
'-- Invoked       : mmodCustomRibbon>IsGroupsListCopyActive ;
'                   mxMapsGroupsListSheet>ControlGroupsList, >PendingGroupsListCopy, >PickGroupsTaxonomyNode,
'                   >SaveGroupsListCopy
'-- Args          : oSheet - the sheet to test, not its codename
'-- Returns       : True for a working copy, False for a list in its library
'-- N.B           : twin of Me>IsAProcessedMapSourceSheet : a registered list lives in a library, a
'                   working copy in the user's workbook. The add-in's own Grps template is excluded
'----------------------------------------------------------
Public Function IsAGroupsListWorkingCopy(ByRef oSheet As Worksheet) As Boolean

    On Error GoTo ErrH:

    If oSheet Is Nothing Then Exit Function
    If Not IsAGroupsListSheet(oSheet.CodeName) Then Exit Function
    If oSheet.Parent Is ThisWorkbook Then Exit Function

    IsAGroupsListWorkingCopy = ThisWorkbook.Maps.MapsLibraries.LibraryOfSheet(oSheet) Is Nothing

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsSheets.IsAGroupsListWorkingCopy", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : True if the sheet is one of the add-in templates (serial
'                   "000" and living in ThisWorkbook). In ActiveWorkbook a "000"
'                   serial is a real sheet (first cross-workbook copy keeps the
'                   template codename) - user rule.
'-- Prerequisites : none
'-- Invoked       : Me>SheetsOfType ; mxMaps>LoadMap, >SetActiveMap
'-- Args          : oSheet - worksheet to test
'-- Returns       : True if an add-in template sheet
'----------------------------------------------------------
Public Function IsATemplateSheet(ByRef oSheet As Object) As Boolean

    On Error GoTo ErrH:

    If Not oSheet.Parent Is ThisWorkbook Then Exit Function
    If Not IsAMapeXlsmSheet(oSheet.CodeName) Then Exit Function
    IsATemplateSheet = (Right$(oSheet.CodeName, ciPREFIX_CODENAME_LEN) = csTEMPLATE_SERIAL)

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsSheets.IsATemplateSheet", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Generic type test, single dispatcher over the IsA*
'                   predicates (keeps IsSheetOfType consistent with them - e.g.
'                   NEWMAPSOURCE is dictionary-based since the template-copy
'                   scheme, not prefix-based).
'-- Prerequisites : none
'-- Invoked       : Me>SheetsOfType
'-- Args          : sCodeName  - sheet codename to test
'                   eSheetType - sheet type to test against
'-- Returns       : True if the codename belongs to the given type
'----------------------------------------------------------
Public Function IsSheetOfType( _
    ByVal sCodeName As String, ByVal eSheetType As peOBJ_MTYPES_SHTTYPES) As Boolean

    On Error GoTo ErrH:

    Select Case eSheetType
        Case peOBJ_MTYPES_SHTTYPE_MAP:                  IsSheetOfType = IsAMapSheet(sCodeName)
        Case peOBJ_MTYPES_SHTTYPE_DATA:                 IsSheetOfType = IsADataSheet(sCodeName)
        Case peOBJ_MTYPES_SHTTYPE_MAPSOURCE:            IsSheetOfType = IsAMapSourceSheet(sCodeName)
        Case peOBJ_MTYPES_SHTTYPE_MAPSOURCETRANSLATION: IsSheetOfType = IsAMapTranslationSheet(sCodeName)
        Case peOBJ_MTYPES_SHTTYPE_GROUPS:               IsSheetOfType = IsAGroupsListSheet(sCodeName)
        Case peOBJ_MTYPES_SHTTYPE_GROUPSTRANSLATION:    IsSheetOfType = IsAGroupsTranslationSheet(sCodeName)
        Case peOBJ_MTYPES_SHTTYPE_GROUPSMATRIX:         IsSheetOfType = IsAGroupsMatrixSheet(sCodeName)
        Case peOBJ_MTYPES_SHTTYPE_CODELIST:             IsSheetOfType = IsACodeListSheet(sCodeName)
        Case peOBJ_MTYPES_SHTTYPE_STANDARDXL:           IsSheetOfType = Not IsAMapeXlsmSheet(sCodeName)
        Case Else
            Err.Raise peERR_ERRHDL_CODENBR_SHEETTYPEUNMAPPED, "mxMapsSheets.IsSheetOfType", _
                "Unmapped sheet type: " & eSheetType
    End Select

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsSheets.IsSheetOfType", Err.Description, Erl

End Function


'--------------------------
' Resolution & existence
'--------------------------

'----------------------------------------------------------
'-- Purpose       : A worksheet by visible name or index, in the given workbook.
'-- Invoked       : Me>GetSheetCodeNameFromName ; mxAppEventsManager>coAppEvent_WorkbookNewSheet ;
'                   mxMapDataSheet>DataSheetOf ; mxMapsLibraries>MoveSheetToLibrary ;
'                   mxMapsLocalizer>FinalizeLocalizedStrings ;
'                   ufDataChoice>UserForm_QueryClose ; ufMapsInfos>UserForm_QueryClose
'-- Args          : oWbk         - workbook to search
'                   vNameOrIndex - visible sheet name or 1-based index
'-- Returns       : the worksheet
'----------------------------------------------------------
Public Function SetSheet(ByRef oWbk As Workbook, ByVal vNameOrIndex As Variant) As Worksheet
    
    On Error GoTo ErrH:
    
    Set SetSheet = oWbk.Worksheets(vNameOrIndex)
    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsSheets.SetSheet", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : The worksheet with that codename in wb, or Nothing
'-- Prerequisites : none
'-- Invoked       : Me>SetRequiredSheetByCodeName, >SheetExistsByCodeName ; mxMap>DataSheet ;
'                   mxMapShapesEventsWatch>GetNonGroupShapesCount ; mxMapSourceSheet>MapTranslationSheetCodeName ;
'                   mxMapsTranslationAuthoring>DiscardTranslationMatrix,
'                   >GuardTranslationMatrixOnClose, >MatrixEntries
'-- Args          : oWbk         - workbook to search
'                   sShtCodeName - sheet codename
'-- Returns       : the worksheet, or Nothing if absent
'----------------------------------------------------------
Public Function SetSheetByCodeName(ByRef oWbk As Workbook, ByVal sShtCodeName As String) As Worksheet

    On Error GoTo ErrH:

Dim sh As Worksheet

    For Each sh In oWbk.Worksheets
        If sh.CodeName = sShtCodeName Then
            Set SetSheetByCodeName = sh
            Exit Function
        End If
    Next

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsSheets.SetSheetByCodeName", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : The worksheet with that codename in the workbook ; raises if absent. Use
'                   SetSheetByCodeName when absence is a legitimate state
'-- Prerequisites : none
'-- Invoked       : 16 procedures in 7 modules : Me (4), mxMapsGroupsListSheet (3), mxMapsTranslationAuthoring
'                   (3), xdevMapshaper (3), mxMap (1), mxMapBackupSheet (1), mxMapSourceSheet (1)
'-- Args          : oWbk         - workbook to search
'                   sShtCodeName - sheet codename
'-- Returns       : the worksheet ; never Nothing
'----------------------------------------------------------
Public Function SetRequiredSheetByCodeName( _
    ByRef oWbk As Workbook, _
    ByVal sShtCodeName As String) As Worksheet

    On Error GoTo ErrH:

Dim sh As Worksheet

    Set sh = SetSheetByCodeName(oWbk, sShtCodeName)
    If sh Is Nothing Then _
        Err.Raise peERR_ERRHDL_CODENBR_SHEETNOTFOUND, "mxMapsSheets.SetRequiredSheetByCodeName", _
            "No sheet with code name '" & sShtCodeName & "' in workbook '" & oWbk.Name & "'."

    Set SetRequiredSheetByCodeName = sh

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsSheets.SetRequiredSheetByCodeName", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : True if a worksheet with that codename exists in wb.
'-- Prerequisites : none
'-- Invoked       : mmodCustomRibbon>RCbDataModify ; mxMap>UpdateDataAndDShapes ;
'                   mxUfCtrlEventsHDataChoice>DatActv, >ObjtCnt
'-- Args          : oWbk         - workbook to search
'                   sShtCodeName - sheet codename
'-- Returns       : True if the sheet exists
'----------------------------------------------------------
Public Function SheetExistsByCodeName(ByRef oWbk As Workbook, ByVal sShtCodeName As String) As Boolean

    On Error GoTo ErrH:

    SheetExistsByCodeName = Not SetSheetByCodeName(oWbk, sShtCodeName) Is Nothing

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsSheets.SheetExistsByCodeName", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : True if a worksheet with that visible name exists in wb.
'-- Prerequisites : none
'-- Invoked       : mxAppEventsManager>coAppEvent_WorkbookNewSheet ;
'                   mxMapsLocalizer>IsLocalizedStringsBeingEdited, >ShowLocalizedStringsForEditing ;
'                   mxMapsTranslationAuthoring>MatrixSheetName ; ufMapsInfos>UserForm_QueryClose
'-- Args          : oWbk       - workbook to search
'                   sSheetName - visible sheet name
'-- Returns       : True if the sheet exists
'----------------------------------------------------------
Public Function SheetExistsByName(ByRef oWbk As Workbook, ByVal sSheetName As String) As Boolean
    
    On Error GoTo ErrH:

Dim sh As Worksheet
    
    For Each sh In oWbk.Worksheets
        If sh.Name = sSheetName Then SheetExistsByName = True: Exit Function
    Next
    
    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsSheets.SheetExistsByName", Err.Description, Erl

End Function

'-- Purpose       : The worksheets of a given type in oWbk, templates excluded,
'                   an optional codename excluded.
'-- Prerequisites : none
'-- Invoked       : mxMapsGroupsListSheet>PendingGroupsListCopy, >PendingGroupsMatrix ;
'                   mxMapsLibrary>SheetsOfType ; mxMapsTranslationAuthoring>DiscardTranslationMatrix,
'                   >GetEditableTranslationMatrices ; ufDataChoice>UserForm_Activate ;
'                   ufFormatting2>GeocodingButtonVisibility ; ufImportFormatting>UserForm_Activate
'-- Args          : eSheetType       - sheet type to collect
'                   oWbk             - workbook to scan (required : since sources moved to the
'                                      libraries there is no sound default, and a silent
'                                      ThisWorkbook returned an empty set for migrated types)
'                   sExcludeCodeName - codename to skip (optional)
'-- Returns       : a Collection of worksheets
'----------------------------------------------------------
Public Function SheetsOfType( _
    ByVal eSheetType As peOBJ_MTYPES_SHTTYPES, _
    ByRef oWbk As Workbook, _
    Optional ByVal sExcludeCodeName As String = vbNullString) As Collection

    On Error GoTo ErrH:

Dim oSheet As Worksheet

    Set SheetsOfType = New Collection
    For Each oSheet In oWbk.Worksheets
        If oSheet.CodeName <> sExcludeCodeName _
         And IsSheetOfType(oSheet.CodeName, eSheetType) _
         And Not IsATemplateSheet(oSheet) Then SheetsOfType.Add oSheet
    Next
    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsSheets.SheetsOfType", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : the template sheet for a runtime-created type (codename = prefix & "000")
'                   Templates live in the add-in ; copies of them get Excel-generated codenames that keep the prefix root
'-- Prerequisites : the template sheet exists in ThisWorkbook.
'-- Invoked       : Me>SetNewSheet, >SourceTemplateSheet ; mxMaps>AddNewMapSourceSheet ;
'                   mxMapsGroupsListSheet>GenerateGroupsListFromMatrix ;
'                   xdevMapshaper>BuildSourcesFromArgSheet
'-- Args          : eSheetType - sheet type whose template is wanted
'-- Returns       : the template worksheet ; fails loud if missing
'----------------------------------------------------------
Public Function TemplateSheet(ByVal eSheetType As peOBJ_MTYPES_SHTTYPES) As Worksheet

    On Error GoTo ErrH:

    Set TemplateSheet = SetRequiredSheetByCodeName(ThisWorkbook, _
        GetSheetCodeNamePrefixFromSheetType(eSheetType) & csTEMPLATE_SERIAL)

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsSheets.TemplateSheet", Err.Description, Erl

End Function


'--------------------------
' Lifecycle
'--------------------------

'----------------------------------------------------------
'-- Purpose       : Creates a worksheet and assigns its identity at creation.
'                   A typed sheet is a copy of the type's template (Excel generates
'                   a unique codename keeping the root) ; a STANDARDXL sheet is a
'                   blank Add, event-guarded (neutralizes coAppEvent_WorkbookNewSheet
'                   auto-naming for this Add). No event/watcher suspension.
'-- Prerequisites : ThisWorkbook.Maps.MapSheetToAddType is restorable (saved/restored here).
'-- Invoked       : 9 procedures in 9 modules : mmodCustomMenus (1), mmodCustomRibbon (1),
'                   mxMapDataSheet (1), mxMaps (1), mxMapsGroupsListSheet (1), mxMapSourceSheet (1),
'                   mxMapsTranslationAuthoring (1), ufMapeXlsmObjects (1), xdevSmokeTest (1)
'-- Args          : oWbk       - target workbook (def. ActiveWorkbook)
'                   oAfter     - sheet to insert after (def. last)
'                   eSheetType - sheet type ; STANDARDXL = plain blank sheet
'-- Returns       : the created worksheet
'----------------------------------------------------------
Public Function SetNewSheet( _
    Optional ByRef oWbk As Workbook, _
    Optional ByRef oAfter As Object, _
    Optional ByVal eSheetType As peOBJ_MTYPES_SHTTYPES = peOBJ_MTYPES_SHTTYPE_STANDARDXL) As Worksheet

    On Error GoTo ErrH:

Dim ws       As Worksheet
Dim eAmbient As peOBJ_MTYPES_SHTTYPES

    Dim mxShtSwitchHold As mxMapsSheetSwitchByCodeHold
    Set mxShtSwitchHold = ThisWorkbook.Maps.BeginSheetSwitchByCodeHold

    If oWbk Is Nothing Then Set oWbk = ActiveWorkbook

'---- Typed sheet : copy of the type's template (Excel generates a unique codename keeping the root)
    If eSheetType <> peOBJ_MTYPES_SHTTYPE_STANDARDXL Then
        Set SetNewSheet = CopySheetTo(TemplateSheet(eSheetType), oWbk, oAfter)
        Exit Function
    End If

'---- Plain blank sheet, event-guarded (neutralizes coAppEvent_WorkbookNewSheet for this Add)
    eAmbient = ThisWorkbook.Maps.MapSheetToAddType
    ThisWorkbook.Maps.MapSheetToAddType = peOBJ_MTYPES_SHTTYPE_STANDARDXL

    If oAfter Is Nothing Then
        Set ws = oWbk.Worksheets.Add(AFTER:=oWbk.Worksheets(oWbk.Worksheets.Count))
    Else
        Set ws = oWbk.Worksheets.Add(AFTER:=oAfter)
    End If

    ThisWorkbook.Maps.MapSheetToAddType = eAmbient

    Set SetNewSheet = ws

    Exit Function

ErrH:
    ThisWorkbook.Maps.MapSheetToAddType = eAmbient
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsSheets.SetNewSheet", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Copies a sheet into oDestWbk ; event-guarded (neutralizes coAppEvent_WorkbookNewSheet
'                   auto-naming) The copy keeps the source's codename root. The source workbook gets a
'                   visible window for the duration, Copy fails #1004 otherwise. Hiding it again marks the
'                   workbook dirty : a caller that changed nothing must reassert Saved = True
'-- Prerequisites : ThisWorkbook.Maps.MapSheetToAddType is restorable (saved/restored here)
'-- Invoked       : Me>SetNewSheet ; mxMapsLibraries>CopySheetToActiveWorkbook, >MoveSheetToLibrary
'                   ; mxMapsLocalizer>ShowLocalizedStringsForEditing ;
'                   mxMapSourceSheet>ShowMapSourceExample ; mxMapsTranslationAuthoring (3
'                   procedures) ; ufDataChoice>UserForm_QueryClose
'-- Args          : oSource  - sheet to copy
'                   oDestWbk - destination workbook
'                   oAfter   - sheet to insert after (def. last)
'-- Returns       : the copied worksheet
'----------------------------------------------------------
Public Function CopySheetTo( _
    ByRef oSource As Object, _
    ByRef oDestWbk As Workbook, _
    Optional ByRef oAfter As Object)

    On Error GoTo ErrH:

Dim ws          As Worksheet
Dim eAmbient    As peOBJ_MTYPES_SHTTYPES
Dim oSrcWbk     As Workbook
Dim oPrevActive As Workbook
Dim bSrcHidden  As Boolean
Dim bDstHidden  As Boolean
Dim bToggled    As Boolean
Dim bScreen     As Boolean
Dim lErrN       As Long, sErrSrc As String, sErrDesc As String, lErrLine As Long

    Dim mxShtSwitchHold As mxMapsSheetSwitchByCodeHold
    Set mxShtSwitchHold = ThisWorkbook.Maps.BeginSheetSwitchByCodeHold

    eAmbient = ThisWorkbook.Maps.MapSheetToAddType
    
    ThisWorkbook.Maps.MapSheetToAddType = peOBJ_MTYPES_SHTTYPE_STANDARDXL

'---- Copy needs a visible window on both ends, or it fails #1004 : libraries are opened hidden. An
'     add-in, which has no window at all, copies fine. The destination is tested after the source has been
'     shown, so a copy inside one workbook unhides it once
    Set oSrcWbk = oSource.Parent
    bSrcHidden = IsHiddenBehindItsWindow(oSrcWbk)
    bDstHidden = IsHiddenBehindItsWindow(oDestWbk)
    bToggled = bSrcHidden Or bDstHidden

    If bToggled Then
        Set oPrevActive = ActiveWorkbook
        bScreen = Application.ScreenUpdating
        Application.ScreenUpdating = False
        If bSrcHidden Then oSrcWbk.Windows(1).Visible = True
        If bDstHidden Then oDestWbk.Windows(1).Visible = True
    End If

'---- the copy is identified by name diff, never by position.
    Dim dctBefore   As gpcDictionary
    Dim oExisting   As Worksheet
    Set dctBefore = New gpcDictionary
    For Each oExisting In oDestWbk.Worksheets
        dctBefore.Add oExisting.Name, True
    Next oExisting

    If oAfter Is Nothing Then
        oSource.Copy AFTER:=oDestWbk.Worksheets(oDestWbk.Worksheets.Count)
    Else
        oSource.Copy AFTER:=oAfter
    End If

    Set ws = Nothing
    For Each oExisting In oDestWbk.Worksheets
        If Not dctBefore.Exists(oExisting.Name) Then Set ws = oExisting: Exit For
    Next oExisting
    If ws Is Nothing Then _
        Err.Raise peERR_ERRHDL_CODENBR_SHEETNOTFOUND, "mxMapsSheets.CopySheetTo", _
            "The copied sheet could not be identified in '" & oDestWbk.Name & "'."

'---- Put the windows back, then the user's workbook back in front : copying into a workbook
'     activates it, and the callers downstream read ActiveWorkbook
    If bToggled Then
        If bDstHidden Then oDestWbk.Windows(1).Visible = False
        If bSrcHidden Then oSrcWbk.Windows(1).Visible = False
        On Error Resume Next
        If Not oPrevActive Is Nothing Then oPrevActive.Activate
        On Error GoTo ErrH:
        Application.ScreenUpdating = bScreen
    End If

    ThisWorkbook.Maps.MapSheetToAddType = eAmbient

    Set CopySheetTo = ws

    Exit Function
    
ErrH:
    lErrN = Err.Number: sErrSrc = Err.Source: sErrDesc = Err.Description: lErrLine = Erl
    On Error Resume Next
    If bDstHidden Then oDestWbk.Windows(1).Visible = False
    If bSrcHidden Then oSrcWbk.Windows(1).Visible = False
    If Not oPrevActive Is Nothing Then oPrevActive.Activate
    If bToggled Then Application.ScreenUpdating = bScreen
    On Error GoTo 0
    ThisWorkbook.Maps.MapSheetToAddType = eAmbient
    fmodErrors_RaiseError lErrN, sErrSrc, "mxMapsSheets.CopySheetTo", sErrDesc, lErrLine

End Function

'----------------------------------------------------------
'-- Purpose       : True when the workbook is hidden behind its only window
'-- Prerequisites : none
'-- Invoked       : Me>CopySheetTo
'-- Args          : oWbk - workbook to test
'-- Returns       : True if it has a window and that window is hidden
'-- N.B           : an add-in has no window (Windows.Count = 0) and returns False here, which
'                   is correct : copying out of the add-in is the template-copy scheme itself
'----------------------------------------------------------
Private Function IsHiddenBehindItsWindow(ByRef oWbk As Workbook) As Boolean

    On Error GoTo ErrH:

    If oWbk Is Nothing Then Exit Function
    If oWbk.Windows.Count = 0 Then Exit Function
    IsHiddenBehindItsWindow = Not oWbk.Windows(1).Visible

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsSheets.IsHiddenBehindItsWindow", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Saves the add-in workbook. Guarantees it is never persisted in visible
'                   mode, and turns a failed write into an explicit error instead of a raw
'                   Excel one surfacing in the middle of a map operation
'-- Prerequisites : none
'-- Invoked       : mxMapsLocalizer>FinalizeLocalizedStrings
'-- Args          : none
'----------------------------------------------------------
Public Sub SaveAddIn()

    On Error GoTo ErrH:

Dim lSaveErr  As Long
Dim sSaveDesc As String

'---- Never persist the add-in visible : a stray IsAddin = False would ship a plain
'     workbook to the next launch
    If Not ThisWorkbook.IsAddin Then ThisWorkbook.IsAddin = True

'---- Dev build only. Checked here and not left to Workbook_BeforeSave alone : that event
'     does not fire while Application.EnableEvents is False
    If Not ThisWorkbook.IsSavable Then _
        Err.Raise peERR_ERRHDL_CODENBR_ADDINSAVEFAILED, "mxMapsSheets.SaveAddIn", _
            "The add-in is saved in the dev build only : " & ThisWorkbook.FullName

'---- The .xlam may sit read-only, on a share, or in a folder being synchronised : the
'     write must be reported as a write failure, not left to surface as an Excel error
    On Error Resume Next
    ThisWorkbook.Save
    lSaveErr = Err.Number: sSaveDesc = Err.Description
    On Error GoTo ErrH:

    If lSaveErr <> 0 Then _
        Err.Raise peERR_ERRHDL_CODENBR_ADDINSAVEFAILED, "mxMapsSheets.SaveAddIn", _
            "The add-in could not be saved (" & lSaveErr & " : " & sSaveDesc & "). " & _
            "Check it is not read-only, locked by another process, or being synchronised : " _
            & ThisWorkbook.FullName

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsSheets.SaveAddIn", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Deletes a sheet, silencing the confirmation dialog by default
'-- Prerequisites : none
'-- Invoked       : mmodCustomMenus>RCbCustomizedDelete ; mxMaps (4 procedures) ;
'                   mxMapsGroupsListSheet>AbandonGroupsListSave, >GenerateGroupsListFromMatrix,
'                   >SaveGroupsListCopy ; mxMapsLibraries>CopySheetToActiveWorkbook, >MoveSheetToLibrary ;
'                   mxMapsLocalizer>FinalizeLocalizedStrings ; mxMapSourceSheet>FinalizeMapSource ;
'                   xdevSmokeTest>SmokeFullCycle
'-- Args          : oSheet  - worksheet to delete
'                   bSilent - True (def.) suppresses the confirmation dialog
'-- Returns       : True if deleted (False if the user cancelled a non-silent delete)
'----------------------------------------------------------
Public Function DeleteSheet(ByRef oSheet As Object, Optional ByVal bSilent As Boolean = True) As Boolean

    On Error GoTo ErrH:

Dim bAlerts As Boolean

    Dim mxShtSwitchHold As mxMapsSheetSwitchByCodeHold
    Set mxShtSwitchHold = ThisWorkbook.Maps.BeginSheetSwitchByCodeHold

    If bSilent Then
        bAlerts = Application.DisplayAlerts
        Application.DisplayAlerts = False
        DeleteSheet = oSheet.Delete
        Application.DisplayAlerts = bAlerts
    Else
        DeleteSheet = oSheet.Delete
    End If

    Exit Function

ErrH:
    Application.DisplayAlerts = True
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsSheets.DeleteSheet", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Replaces the content of an existing sheet with another sheet's content (values + formats)
'                   The target sheet object survives, its codename and every backup reference stay valid
'-- Prerequisites : oTarget and oSource are worksheets
'-- Invoked       : mxMapsGroupsListSheet>SaveGroupsListCopy ; mxMapsLocalizer>FinalizeLocalizedStrings ;
'                   mxMapSourceSheet>FinalizeMapSource
'-- Args          : oTarget - sheet whose content is replaced (kept)
'                   oSource - sheet read for the new content
'----------------------------------------------------------
Public Sub ReplaceSheetContents(ByRef oTarget As Object, ByRef oSource As Object)

    On Error GoTo ErrH:

    oTarget.Cells.Clear
    oSource.UsedRange.Copy oTarget.Range(oSource.UsedRange.Address)
    Application.CutCopyMode = False

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsSheets.ReplaceSheetContents", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Lifts a sheet's protection, whatever its current state, and takes its credits notice off
'-- Prerequisites : none
'-- Invoked       : mxMaps>SetWorkbookMapsProtection ; mxMap>UnprotectMapSheet ;
'                   mxAppEventsManager>EndSaveProtection
'-- Args          : oSheet - the sheet to free ; Nothing is tolerated
'-- N.B           : deliberately a sheet operation, not a map one : it has to run before the map
'                   is loaded, and at that point no mxMap exists for the sheet yet.
'----------------------------------------------------------
Public Sub UnprotectSheet(ByRef oSheet As Worksheet)

    On Error GoTo ErrH:

    If oSheet Is Nothing Then Exit Sub
    If oSheet.ProtectContents Or oSheet.ProtectDrawingObjects Then
        oSheet.Unprotect
        RemoveMapDisclaimer oSheet
    End If

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsSheets.UnprotectSheet", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Puts the credits notice on a map sheet - the slanted text a protected map carries, the
'                   one sign of the add-in that travels with the file
'-- Prerequisites : the sheet is not protected yet : a protected sheet refuses a new shape
'-- Invoked       : mxMap>ProtectMapSheet
'-- Args          : oSheet - the map sheet
'-- N.B           : on the sheet passed, never on ActiveSheet : a closing workbook is walked map by map,
'                   and its active sheet may be a data sheet
'-- N.B           : idempotent - a notice already there is left as it is
'-- N.B           : English for every user : the recipient of a map file may not share the author's language
'----------------------------------------------------------
Public Sub AddMapDisclaimer(ByRef oSheet As Worksheet)

    On Error GoTo ErrH:

Dim oTxt        As Shape
Dim sTxt        As String
Dim dblAngle    As Double
Dim dblHeight   As Double
Const cdblTOPMARGIN As Double = 10

    If oSheet Is Nothing Then Exit Sub
    If Not MapDisclaimerOf(oSheet) Is Nothing Then Exit Sub

    sTxt = "Made with the MapeXlsm add-in. Download it at mapexlsm.fr" _
            & vbCrLf & "You can unprotect this sheet." _
            & vbCrLf & "Please do not remove the credits box underneath the map"
    Set oTxt = oSheet.Shapes.AddTextEffect( _
        msoTextEffect45, _
        sTxt, _
        "+mn-lt", _
        30, _
        msoTrue, _
        msoFalse, _
        100, 100)
    With oTxt
        .Name = csDISCLAIMER_SHAPENAME
        With .TextFrame2.TextRange.Characters
            With .ParagraphFormat
                .FirstLineIndent = 0
                .Alignment = msoAlignCenter
            End With
            With .Font
                .Bold = msoTrue
                .Fill.Visible = msoTrue
                .Fill.ForeColor.ObjectThemeColor = msoThemeColorBackground2
                .Fill.Solid
                .Line.Visible = msoFalse
                .Spacing = 0.5
            End With
        End With
        .IncrementRotation 334.67395
        '-- a shape turns around its center and Top ignores the rotation : the text is lowered by what the slant
        '   adds above it, or its upper end would leave the sheet
        dblAngle = .Rotation * Application.WorksheetFunction.PI / 180
        dblHeight = .Width * Abs(Sin(dblAngle)) + .Height * Abs(Cos(dblAngle))
        .top = cdblTOPMARGIN + (dblHeight - .Height) / 2
    End With

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsSheets.AddMapDisclaimer", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Takes the credits notice off a sheet, when it carries one
'-- Prerequisites : the sheet is unprotected
'-- Invoked       : Me>UnprotectSheet
'-- Args          : oSheet - the sheet
'----------------------------------------------------------
Private Sub RemoveMapDisclaimer(ByRef oSheet As Worksheet)

    On Error GoTo ErrH:

Dim oTxt As Shape

    Set oTxt = MapDisclaimerOf(oSheet)
    If Not oTxt Is Nothing Then oTxt.Delete

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsSheets.RemoveMapDisclaimer", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : The credits notice of a sheet
'-- Prerequisites : none
'-- Invoked       : Me>AddMapDisclaimer, >RemoveMapDisclaimer
'-- Args          : oSheet - the sheet
'-- Returns       : the shape ; Nothing when the sheet carries none - Tolerant by contract
'-- N.B           : one lookup by name, its failure read as absence : the only way Shapes(name) fails on a
'                   live sheet. Walking the shapes would cost the whole map, tens of thousands of shapes
'                   for the French municipalities
'----------------------------------------------------------
Private Function MapDisclaimerOf(ByVal oSheet As Worksheet) As Shape

    On Error Resume Next
    Set MapDisclaimerOf = oSheet.Shapes(csDISCLAIMER_SHAPENAME)
    Err.Clear: On Error GoTo 0

End Function


