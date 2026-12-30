VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "mxMapsLocalizer"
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
' Class name    :   mxMapsLocalizer
' Hierarchy     :   ThisWorkbook > mxMaps > mxMapsLocalizer
' Purpose       :   Project-wide i18n : builds i18n keys, resolves localized
'                   strings (interface + map-source overlay), and drives the
'                   translation-matrix authoring flow (create / control / move).
' Depends on    :   mxMaps, mxMap, mxMapIDsHandler, mxMapSourceSheet, gpcTable, gpcDictionary, fmodRangesFunctions,
'                   fmodMessagesFunctions
'
'------------------------------------------------------------------------------


'--------------------------------------
' Enumerations
'--------------------------------------
' Public  Enum peFCT_TRNSMX_COLINDXS                                                    : column indexes of the array returned by the Get18nMatrixSheetArray
' Public  Enum peI18N_CONTAINER_TYPES                                                   : i18n key container type component
' Public  Enum peI18N_CONTAINER_NAMES                                                   : i18n key container name component
' Public  Enum peI18N_OBJECT_TYPES                                                      : i18n key object type component
' Public  Enum peI18N_TEXT_TYPES                                                        : i18n key text type component
' Public  Enum peI18N_TMODES_STORES                                                     : i18n sources
'--------------------------------------

'--------------------------------------
' Properties
'--------------------------------------
' Language                              String                              Read-Write  : current UI language (persisted to settings)
' SourceLanguageCode                    String                              Read-Only   : source language code
' NoLocalizationTag                     String                              Read-Only   : the Tag that keeps a control out of LocalizeForm
' LocalizedStringsTable                 gpcTable                            Read-Write  : the loaded i18n string table
'--------------------------------------

'--------------------------------------
' Methods
'--------------------------------------
' === Interface localization ===
' Public  GetText                       (ByVal sStringID As String, _
'                                        Optional sArgLang As String = "") As String    : localized string for a key (fallback to English)
' Public  SetI18nContainerType          (ByVal eType As peI18N_CONTAINER_TYPES) _
'                                                                          As String    : container-type enum -> key token
' Public  SetI18nContainerName          (ByVal eName As peI18N_CONTAINER_NAMES) _
'                                                                          As String    : container-name enum -> key token
' Public  SetI18nObjectType             (ByVal eType As peI18N_OBJECT_TYPES) As String  : object-type enum -> key token
' Public  SetI18nTextType               (ByVal eType As peI18N_TEXT_TYPES) As String    : text-type enum -> key token
' Public  SetI18nKey                    (ByVal eContainerType As peI18N_CONTAINER_TYPES, _
'                                        ByVal eContainerName As peI18N_CONTAINER_NAMES, _
'                                        ByVal eObjectType As peI18N_OBJECT_TYPES, _
'                                        ByVal eTextType As peI18N_TEXT_TYPES, _
'                                        ByVal sTextID As String) As String             : assembles a fully-qualified i18n key
' Public  LocalizeForm                  (ByVal oForm As Object)                         : localizes a UserForm (caption + controls)
' Private LocalizeControls              (ByVal oControls As Object, _
'                                        ByVal eForm As peI18N_CONTAINER_NAMES, _
'                                        ByVal oKeys As gpcDictionary, _
'                                        ByVal oSeen As gpcDictionary)                  : recursively localizes controls (captions + tooltips)
'
' === Languages ===
' Public  GetLanguageLabel              (ByVal sLangCode As String) As String           : LCID code -> native language name
' Public  ContentLanguages              () As Variant                                   : the languages the content is written in, not the interface's
' Public  GetMapAvailableLanguages      (ByVal mxMp As mxMap) As Variant                : a map's languages ; delegates to the one below
' Public  GetSourceAvailableLanguages   (ByVal mxSrcSht As mxMapSourceSheet, _
'                                        [ByVal sDefaultLang As String]) As Variant     : a source's languages : native, its matrix, its code lists
'
' === Map source labels translation ===
' Public  GetLocalizedMapItemText       (ByRef oOwnerWorkbook As Workbook, _
'                                        ByVal sTranslatSheetCodeName As String, _
'                                        ByVal sTargetLang As String, _
'                                        ByVal sItemKey As String, _
'                                        ByVal eTextType As peOBJ_MAPSRC_TXTTYPES, _
'                                        ByVal vItemDfltTxt As Variant) As Variant      : map-item label from the MapT overlay, or default
' Public  GetMapSourceTextType          (ByVal eTextType As peOBJ_MAPSRC_TXTTYPES) _
'                                                                          As String    : map-source text-type enum -> token
' Private LoadMapTranslations           (ByRef oOwnerWorkbook As Workbook, _
'                                        ByVal sTranslatSheetCodeName As String, _
'                                        ByVal sTargetLang As String) As gpcDictionary  : loads a MapT overlay into a dictionary
'
' === Localized_Strings editing ===
' Private LoadLocalizedStringsTable     ()                                              : (re)loads the i18n table from the add-in sheet
' Public  ShowLocalizedStringsForEditing()                                              : copies the i18n sheet to the visible workbook
' Public  FinalizeLocalizedStrings      ()                                              : replaces the add-in i18n sheet with the edited copy
' Public  IsLocalizedStringsBeingEdited () As Boolean                                   : True if an editable copy is present
' Private DuplicateLocalizedStringsHeader _
'                                       (ByVal ws As Worksheet) As String               : first duplicated language header, or ""
'--------------------------------------


Option Explicit


'----- Class properties variables
Private cpIDsHandler                        As mxMapIDsHandler
Private cpLocalizedStringsTable             As gpcTable
Private cpLanguage                          As String


'---- Class variables
Private cdctMapSourceTranslations           As gpcDictionary
Private csMapTransCacheKey                  As String
Private coMapTransCacheWorkbook             As Workbook     'the workbook the cached matrix was read in


'---- Class constants
Private Const ciLOCALIZEDSTRINGSTABLE1STCOL As Integer = 6
Private Const csLOCALIZEDSTRINGSSHEETNAME   As String = "Localized_Strings"
Private Const csNOLOCTAG                    As String = "NoLoc"
Private Const csLANG_SOURCE                 As String = "SrcLang" 'Constant used for map source language column ; Short and space-free : the ribbon builds its item IDs by concatenation.
Private Const csLANG_TEXTFALLBACK           As String = "1033"    'a text the table lacks in the language asked is read in English
Private Const csCONTENT_LANGUAGES           As String = _
    "1033|2057|1036|1031|2070|3082|1040|1043|1030|1053|1044|1029|1045|1048|1050|1032|1026|1035|1038" 'the content languages, in the column order of the Codes_* sheets


'----------------------------------------------------------
' Public enumerations
'----------------------------------------------------------

'-- Column indexes of the arrays returned by the Get18nMatrixSheetArray functions and by
'   mxMapsTranslationAuthoring>MatrixEntries
'   N.B: duplicates the first columns of ceRNG_TRNSMX_COL on purpose, keep both enums in sync if the matrix layout changes.
Public Enum peFCT_TRNSMX_COLINDXS
    peFCT_TRNSMX_COLINDX_KEY = 1          'item key (map item / group key)
    peFCT_TRNSMX_COLINDX_KIND             'text type (peOBJ_MAPSRC_TXTTYPES label)
    peFCT_TRNSMX_COLINDX_TEXT             'the text itself : native, or in the language asked for (MatrixEntries)
End Enum

'-- i18n key dimensions
'      Key = <ContainerType>_<ContainerShortName>_<ObjectType>_<TextType>_<TextID>
'            ex : UFM_UFRLDSHP_CTL_CPTN_CHKBOX_CATFONT

Public Enum peI18N_CONTAINER_TYPES          '3 char
    pei18N_CONTAINER_TYPE_ERR               'ERR - error
    pei18N_CONTAINER_TYPE_MBX               'MBX - messagebox
    pei18N_CONTAINER_TYPE_MNU               'MNU - menu
    pei18N_CONTAINER_TYPE_PJT               'PJT - project
    pei18N_CONTAINER_TYPE_RBN               'RBN - ribbon
    pei18N_CONTAINER_TYPE_UFM               'UFM - user form
    pei18N_CONTAINER_TYPE_WKS               'WKS - worksheet
End Enum

Public Enum peI18N_CONTAINER_NAMES          '8 char
    peI18N_CONTAINER_NAME_COLORING          'COLORING - Coloring methods
    peI18N_CONTAINER_NAME_CSTRIBBON         'CSTRIBBN - Customized ribbon
    peI18N_CONTAINER_NAME_DATATYPE          'DATATYPE - DataType
    peI18N_CONTAINER_NAME_DATASHEET         'DTASHEET - DataSheet
    peI18N_CONTAINER_NAME_EDITMAPSHEET      'EDTMPSHT - MapeXlsm sheet editing methods
    peI18N_CONTAINER_NAME_ERRHANDLING       'ERRHDLNG - Error handling
    peI18N_CONTAINER_NAME_LAYERIDS          'LAYERIDS - Layer IDs
    peI18N_CONTAINER_NAME_MAPSLICENCE       'MAPSLICN - licence regime
    peI18N_CONTAINER_NAME_PROJPROP          'PROJPROP - Projection properties
    peI18N_CONTAINER_NAME_PROJTYPS          'PROJTYPS - Projection types
    peI18N_CONTAINER_NAME_SECTORSGROUPS     'SECTGRPS - Sectors groups
    peI18N_CONTAINER_NAME_SHEETMENU         'SHEETMNU - Sheet menu
    peI18N_CONTAINER_NAME_UFDATACHOICE      'UFDCHOIC - ufDataChoice
    peI18N_CONTAINER_NAME_UFFORMATTING      'UFFORMTG - ufFormatting
    peI18N_CONTAINER_NAME_UFGROUPSMODIFY    'UFGRMDFY - ufGroupsModification
    peI18N_CONTAINER_NAME_UFGROUPSASSIGN    'UFGRASGN - ufGroupsAssignment
    peI18N_CONTAINER_NAME_UFIMPORTFMT       'UFIFORMT - ufImportFormatting
    peI18N_CONTAINER_NAME_UFLICENCE         'UFLICENC - ufLicence
    peI18N_CONTAINER_NAME_UFMAPCHOICE       'UFMCHOIC - ufMapChoice
    peI18N_CONTAINER_NAME_UFMAPINFOS        'UFMINFOS - ufMapInfos
    peI18N_CONTAINER_NAME_UFMXOBJECTS       'UFMXOBJS - ufMapeXlsmObjects
    peI18N_CONTAINER_NAME_UFNEWGRPSMATRIX   'UFNWGMTX - ufNewGroupsMatrix
    peI18N_CONTAINER_NAME_UFNEWMAPSOURCE    'UFNWMSRC - ufAddNewMapSource
    peI18N_CONTAINER_NAME_UFPROGRESSBAR     'UFPRGSBR - ufProgressBar
    peI18N_CONTAINER_NAME_UFSHAPESATTS      'UFRLDSHP - ufShapesAttributes
    peI18N_CONTAINER_NAME_UFSHAPESVIS       'UFSHPVIS - ufShapesVisibility
    peI18N_CONTAINER_NAME_UFSOURCECDSPC     'UFSRCCSP - ufSourceCodeSpaces
    peI18N_CONTAINER_NAME_UFSOURCEGEOREF    'UFSRCGEO - ufSourceGeoreferencing
    peI18N_CONTAINER_NAME_UFSVGIMPORT       'UFSVGIMP - ufSvgImportWizard
    peI18N_CONTAINER_NAME_UFTAXONOMYPICKER  'UFTXNPCK - ufTaxonomyNodePicker
    peI18N_CONTAINER_NAME_USERINFO          'USRINFOS - User information
    peI18N_CONTAINER_NAME_USERWARNING       'USRWARNG - User warning
End Enum

Public Enum peI18N_OBJECT_TYPES             '3 char
    peI18N_OBJECT_TYPE_CELL                 'CLL - cell
    peI18N_OBJECT_TYPE_CONTROL              'CTL - control
    peI18N_OBJECT_TYPE_FORM                 'FRM - form
    peI18N_OBJECT_TYPE_MESSAGE              'MSG - message
    peI18N_OBJECT_TYPE_OBJECT               'OBJ - object
End Enum

Public Enum peI18N_TEXT_TYPES               '4 char
    peI18N_TEXT_TYPE_CAPTION                'CPTN - caption
    peI18N_TEXT_TYPE_LABEL                  'LBEL - label
    peI18N_TEXT_TYPE_SCREENTIP              'SCTP - screentip
    peI18N_TEXT_TYPE_SUPERTIP               'SPTP - supertip
    peI18N_TEXT_TYPE_TEXT                   'TEXT - text
    peI18N_TEXT_TYPE_TITLE                  'TITL - title
    peI18N_TEXT_TYPE_TOOLTIP                'TTIP - tool tip
    peI18N_TEXT_TYPE_VALUE                  'VLUE - value
End Enum

Public Enum peI18N_TMODES_STORES
    peI18N_TMODES_STORE_MAPTRANSMATRIX = 0  'map source translation matrix MapT<serial>
    peI18N_TMODES_STORE_ADDINSTRARRAY       'interface strings table Localized_Strings
    peI18N_TMODES_STORE_USERTYPED           'user typed labels
End Enum


'----------------------------------------------------------
' Properties
'----------------------------------------------------------

''''''''''''''
' Language
''''''''''''''
Public Property Let Language(sLanguageKey As String)
    cpLanguage = sLanguageKey
End Property

Public Property Get Language() As String
    Language = cpLanguage
End Property

''''''''''''''
' SourceLanguageCode
''''''''''''''
'----------------------------------------------------------
'-- Purpose       : The reserved language code meaning "the source's own language" - a legitimate
'                   value of a map source's Language setting, never an LCID
'-- Prerequisites : none
'-- Invoked       : mxMapsTranslationAuthoring>MatrixEntries ;
'                   mxMapsNumbersUtils>LanguageSeparators
'----------------------------------------------------------
Public Property Get SourceLanguageCode() As String
    SourceLanguageCode = csLANG_SOURCE
End Property

''''''''''''''
' NoLocalizationTag
''''''''''''''
'-- a control whose Tag is this value keeps the caption its form gave it (LocalizeControls skips it)
Public Property Get NoLocalizationTag() As String
    NoLocalizationTag = csNOLOCTAG
End Property

''''''''''''''
' LocalizedStringsTable
''''''''''''''
Public Property Set LocalizedStringsTable(gpcLocalizedStringsTable As gpcTable)
     Set cpLocalizedStringsTable = gpcLocalizedStringsTable
End Property

Public Property Get LocalizedStringsTable() As gpcTable
    Set LocalizedStringsTable = cpLocalizedStringsTable
End Property


'----------------------------------------------------------
' Methods
'----------------------------------------------------------


'--------------------------
' Interface localization
'--------------------------

'----------------------------------------------------------
'-- Purpose       : Project-wide accessor for a localized string. Falls back to English when the
'                   language read has no column, or no text for the key
'-- Prerequisites : LocalizedStringsTable loaded.
'-- Invoked       : 80 procedures in 50 modules, the most frequent : ufFormatting2 (6), mxMaps (5),
'                   ufMapeXlsmObjects (5), Me (4), mxMapColoring (4), mxMapFormatter (3),
'                   mxMapSourceSheet (3), mxDataShapes (2), mxMapShapesEventsWatch (2),
'                   mxMapsProjections (2), mxUfCtrlEventsHFormatting2 (2) ...
'-- Args          : sStringID - i18n key
'                   sArgLang  - optional language : the map's, for a text written on the map ; the
'                               interface language when omitted
'-- Returns       : the localized string
'-- N.B           : the words the add-in writes on a map never follow the interface language : a
'                   German map drawn under a French interface shows English until the table has German
'----------------------------------------------------------
Public Function GetText(ByVal sStringID As String, Optional sArgLang As String = "") As String

    On Error GoTo ErrH:

Dim sLang       As String

    sLang = sArgLang
    If Len(sLang) = 0 Then sLang = Me.Language
    If Not Me.LocalizedStringsTable.ContainsList(sLang) Then sLang = csLANG_TEXTFALLBACK
    GetText = Me.LocalizedStringsTable(sLang, sStringID)
    If Len(GetText) = 0 And sLang <> csLANG_TEXTFALLBACK Then _
        GetText = Me.LocalizedStringsTable(csLANG_TEXTFALLBACK, sStringID)

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsLocalizer.GetText", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Maps the enum member to its i18n key token.
'-- Prerequisites : none
'-- Invoked       : Me>SetI18nKey
'-- Args          : eType - the enum member
'-- Returns       : the 3-char container-type key token
'----------------------------------------------------------
Public Function SetI18nContainerType(ByVal eType As peI18N_CONTAINER_TYPES) As String
    Select Case eType
        Case pei18N_CONTAINER_TYPE_ERR: SetI18nContainerType = "ERR"
        Case pei18N_CONTAINER_TYPE_MBX: SetI18nContainerType = "MBX"
        Case pei18N_CONTAINER_TYPE_MNU: SetI18nContainerType = "MNU"
        Case pei18N_CONTAINER_TYPE_PJT: SetI18nContainerType = "PJT"
        Case pei18N_CONTAINER_TYPE_RBN: SetI18nContainerType = "RBN"
        Case pei18N_CONTAINER_TYPE_UFM: SetI18nContainerType = "UFM"
        Case pei18N_CONTAINER_TYPE_WKS: SetI18nContainerType = "WKS"
    End Select
End Function

'----------------------------------------------------------
'-- Purpose       : Maps the enum member to its i18n key token.
'-- Prerequisites : none
'-- Invoked       : Me>SetI18nKey
'-- Args          : eName - the enum member
'-- Returns       : the 8-char container-name key token
'----------------------------------------------------------
Public Function SetI18nContainerName(ByVal eName As peI18N_CONTAINER_NAMES) As String
    Select Case eName
        Case peI18N_CONTAINER_NAME_COLORING:         SetI18nContainerName = "COLORING"
        Case peI18N_CONTAINER_NAME_CSTRIBBON:        SetI18nContainerName = "CSTRIBBN"
        Case peI18N_CONTAINER_NAME_DATATYPE:         SetI18nContainerName = "DATATYPE"
        Case peI18N_CONTAINER_NAME_DATASHEET:        SetI18nContainerName = "DTASHEET"
        Case peI18N_CONTAINER_NAME_EDITMAPSHEET:     SetI18nContainerName = "EDTMPSHT"
        Case peI18N_CONTAINER_NAME_ERRHANDLING:      SetI18nContainerName = "ERRHDLNG"
        Case peI18N_CONTAINER_NAME_LAYERIDS:         SetI18nContainerName = "LAYERIDS"
        Case peI18N_CONTAINER_NAME_MAPSLICENCE:      SetI18nContainerName = "MAPSLICN"
        Case peI18N_CONTAINER_NAME_PROJPROP:         SetI18nContainerName = "PROJPROP"
        Case peI18N_CONTAINER_NAME_PROJTYPS:         SetI18nContainerName = "PROJTYPS"
        Case peI18N_CONTAINER_NAME_SECTORSGROUPS:    SetI18nContainerName = "SECTGRPS"
        Case peI18N_CONTAINER_NAME_SHEETMENU:        SetI18nContainerName = "SHEETMNU"
        Case peI18N_CONTAINER_NAME_UFDATACHOICE:     SetI18nContainerName = "UFDCHOIC"
        Case peI18N_CONTAINER_NAME_UFFORMATTING:     SetI18nContainerName = "UFFORMTG"
        Case peI18N_CONTAINER_NAME_UFGROUPSASSIGN:   SetI18nContainerName = "UFGRASGN"
        Case peI18N_CONTAINER_NAME_UFGROUPSMODIFY:   SetI18nContainerName = "UFGRMDFY"
        Case peI18N_CONTAINER_NAME_UFIMPORTFMT:      SetI18nContainerName = "UFIFORMT"
        Case peI18N_CONTAINER_NAME_UFLICENCE:        SetI18nContainerName = "UFLICENC"
        Case peI18N_CONTAINER_NAME_UFMAPCHOICE:      SetI18nContainerName = "UFMCHOIC"
        Case peI18N_CONTAINER_NAME_UFMAPINFOS:       SetI18nContainerName = "UFMINFOS"
        Case peI18N_CONTAINER_NAME_UFMXOBJECTS:      SetI18nContainerName = "UFMXOBJS"
        Case peI18N_CONTAINER_NAME_UFNEWGRPSMATRIX:  SetI18nContainerName = "UFNWGMTX"
        Case peI18N_CONTAINER_NAME_UFNEWMAPSOURCE:   SetI18nContainerName = "UFNWMSRC"
        Case peI18N_CONTAINER_NAME_UFPROGRESSBAR:    SetI18nContainerName = "UFPRGSBR"
        Case peI18N_CONTAINER_NAME_UFSHAPESATTS:     SetI18nContainerName = "UFRLDSHP"
        Case peI18N_CONTAINER_NAME_UFSHAPESVIS:      SetI18nContainerName = "UFSHPVIS"
        Case peI18N_CONTAINER_NAME_UFSOURCECDSPC:    SetI18nContainerName = "UFSRCCSP"
        Case peI18N_CONTAINER_NAME_UFSOURCEGEOREF:   SetI18nContainerName = "UFSRCGEO"
        Case peI18N_CONTAINER_NAME_UFSVGIMPORT:      SetI18nContainerName = "UFSVGIMP"
        Case peI18N_CONTAINER_NAME_UFTAXONOMYPICKER: SetI18nContainerName = "UFTXNPCK"
        Case peI18N_CONTAINER_NAME_USERINFO:         SetI18nContainerName = "USRINFOS"
        Case peI18N_CONTAINER_NAME_USERWARNING:      SetI18nContainerName = "USRWARNG"
    End Select
End Function

'----------------------------------------------------------
'-- Purpose       : Maps the enum member to its i18n key token.
'-- Prerequisites : none
'-- Invoked       : Me>SetI18nKey
'-- Args          : eType - the enum member
'-- Returns       : the 3-char object-type key token
'----------------------------------------------------------
Public Function SetI18nObjectType(ByVal eType As peI18N_OBJECT_TYPES) As String
    Select Case eType
        Case peI18N_OBJECT_TYPE_CELL:    SetI18nObjectType = "CLL"
        Case peI18N_OBJECT_TYPE_CONTROL: SetI18nObjectType = "CTL"
        Case peI18N_OBJECT_TYPE_FORM:    SetI18nObjectType = "FRM"
        Case peI18N_OBJECT_TYPE_MESSAGE: SetI18nObjectType = "MSG"
        Case peI18N_OBJECT_TYPE_OBJECT:  SetI18nObjectType = "OBJ"
    End Select
End Function

'----------------------------------------------------------
'-- Purpose       : Maps the enum member to its i18n key token.
'-- Prerequisites : none
'-- Invoked       : Me>SetI18nKey
'-- Args          : eType - the enum member
'-- Returns       : the 4-char text-type key token
'----------------------------------------------------------
Public Function SetI18nTextType(ByVal eType As peI18N_TEXT_TYPES) As String
    Select Case eType
        Case peI18N_TEXT_TYPE_CAPTION:   SetI18nTextType = "CPTN"
        Case peI18N_TEXT_TYPE_LABEL:     SetI18nTextType = "LBEL"
        Case peI18N_TEXT_TYPE_SCREENTIP: SetI18nTextType = "SCTP"
        Case peI18N_TEXT_TYPE_SUPERTIP:  SetI18nTextType = "SPTP"
        Case peI18N_TEXT_TYPE_TEXT:      SetI18nTextType = "TEXT"
        Case peI18N_TEXT_TYPE_TITLE:     SetI18nTextType = "TITL"
        Case peI18N_TEXT_TYPE_TOOLTIP:   SetI18nTextType = "TTIP"
        Case peI18N_TEXT_TYPE_VALUE:     SetI18nTextType = "VLUE"
    End Select
End Function

'----------------------------------------------------------
'-- Purpose       : Assembles a fully-qualified i18n key from its dimensions.
'                   sTextID may itself contain separators (ex "ChkBox_CatFont")
'-- Prerequisites : none
'-- Invoked       : Me>LocalizeControls, >LocalizeForm ; xdevI18nFunctions>xdevAuditControls,
'                   >xdevAuditFormI18nKeys
'-- Args          : eContainerType - container type dimension
'                   eContainerName - container name dimension
'                   eObjectType    - object type dimension
'                   eTextType      - text type dimension
'                   sTextID        - trailing text id (upper-cased)
'-- Returns       : the assembled i18n key, in upper-cased to match the table convention
'----------------------------------------------------------
Public Function SetI18nKey( _
    ByVal eContainerType As peI18N_CONTAINER_TYPES, _
    ByVal eContainerName As peI18N_CONTAINER_NAMES, _
    ByVal eObjectType As peI18N_OBJECT_TYPES, _
    ByVal eTextType As peI18N_TEXT_TYPES, _
    ByVal sTextID As String) As String

    On Error GoTo ErrH:

Dim sSep As String
    
    sSep = ThisWorkbook.PROJECTSTRINGSPLITTER

    SetI18nKey = SetI18nContainerType(eContainerType) & sSep & _
                 SetI18nContainerName(eContainerName) & sSep & _
                 SetI18nObjectType(eObjectType) & sSep & _
                 SetI18nTextType(eTextType) & sSep & _
                 UCase$(sTextID)

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsLocalizer.SetI18nKey", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Localizes a UserForm : sets its caption then all its controls.
'-- Prerequisites : oForm exposes UfI18nID ; the form's keys exist in the table.
'-- Invoked       : 11 procedures in 11 modules : ufAddNewGroupsMatrix (1), ufAddNewMapSource (1),
'                   ufFormatting2 (1), ufGroupsModification (1), ufImportFormatting (1), ufMapChoice
'                   (1), ufMapeXlsmObjects (1), ufReloadShapesAttributes (1), ufShapesVisibility (1),
'                   ufSourceCodeSpaces (1), ufSourceGeoreferencing (1)
'-- Args          : oForm - the UserForm to localize
'----------------------------------------------------------
Public Sub LocalizeForm(ByVal oForm As Object)

    On Error GoTo ErrH:

Dim oKeys As gpcDictionary
Dim oSeen As gpcDictionary
Dim sKey  As String
Dim eForm As peI18N_CONTAINER_NAMES

    eForm = oForm.UfI18nID
    Set oKeys = Me.LocalizedStringsTable.RowsHeaders
    Set oSeen = New gpcDictionary

'---- Sets form title
    sKey = Me.SetI18nKey(pei18N_CONTAINER_TYPE_UFM, eForm, peI18N_OBJECT_TYPE_FORM, peI18N_TEXT_TYPE_TITLE, "TITLE")
    If Not oKeys.Exists(sKey) Then Err.Raise peERR_ERRHDL_CODENBR_I18NKEYMISSING, "mxMapsLocalizer.LocalizeForm", "missing key : " & sKey
    fmodMessagesFunctions.SetFormTitle oForm, Me.GetText(sKey)

'---- Sets controls text
    LocalizeControls oForm.Controls, eForm, oKeys, oSeen

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsLocalizer.LocalizeForm", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Recursively localizes a controls collection (captions + tooltips), skipping NoLoc-tagged controls
'-- Prerequisites : dctKeys = LocalizedStringsTable.RowsHeaders
'-- Invoked       : Me>LocalizeForm
'-- Args          : oControls - controls collection to localize
'                   eForm     - the form's i18n container name
'                   dctKeys   - existing i18n keys (for lookups)
'                   dctSeen   - already-processed control names (dedup)
'----------------------------------------------------------
Private Sub LocalizeControls( _
    ByVal oControls As Object, _
    ByVal eForm As peI18N_CONTAINER_NAMES, _
    ByVal dctKeys As gpcDictionary, _
    ByVal dctSeen As gpcDictionary)

    On Error GoTo ErrH:

Dim oCtrl As MSForms.control
Dim oPage As MSForms.Page
Dim sKey  As String, sLabel As String
Dim sTAF  As String

    For Each oCtrl In oControls

        '-- process each control once (flat collection and recursion overlap)
        If dctSeen.Exists(oCtrl.Name) Then GoTo NextControl
        dctSeen.Add oCtrl.Name, True

        '-- ".Tag = ""NoLoc""" excludes controls from localization
        If oCtrl.Tag = csNOLOCTAG Then GoTo NextControl
        
        '-- a CLabel is a read-out (spinbutton / scrollbar value), never a caption : excluded by convention,
        '   wherever it sits
        If cpIDsHandler.HasControlPrefix(oCtrl.Name, peCLabel) Then GoTo NextControl

        sTAF = cpIDsHandler.GetControlTypeAndFunction(oCtrl.Name)

        Select Case TypeName(oCtrl)

            Case "Frame"
                sKey = Me.SetI18nKey(pei18N_CONTAINER_TYPE_UFM, eForm, peI18N_OBJECT_TYPE_CONTROL, peI18N_TEXT_TYPE_CAPTION, sTAF)
                If dctKeys.Exists(sKey) Then
                    oCtrl.Caption = Me.GetText(sKey)
                Else
                '-- the data-shape frames of ufFormatting2 carry their label in their name, and have no key of
                '   their own. Every other frame must have one
                    sLabel = cpIDsHandler.GetLabelFromSuffix(cpIDsHandler.GetDataShapeTypeFromID(oCtrl.Name))
                    If Len(sLabel) = 0 Then _
                        Err.Raise peERR_ERRHDL_CODENBR_I18NKEYMISSING, "mxMapsLocalizer.LocalizeControls", "missing key : " & sKey
                    oCtrl.Caption = sLabel
                End If
                LocalizeControls oCtrl.Controls, eForm, dctKeys, dctSeen        '-- recurse into frame

            Case "Label", "CheckBox", "CommandButton", "OptionButton", "ToggleButton"
                sKey = Me.SetI18nKey(pei18N_CONTAINER_TYPE_UFM, eForm, peI18N_OBJECT_TYPE_CONTROL, peI18N_TEXT_TYPE_CAPTION, sTAF)
                If Not dctKeys.Exists(sKey) Then Err.Raise peERR_ERRHDL_CODENBR_I18NKEYMISSING, "mxMapsLocalizer.LocalizeControls", "missing key : " & sKey
                oCtrl.Caption = Me.GetText(sKey)

            Case "MultiPage"
                For Each oPage In oCtrl.Pages
                    sKey = Me.SetI18nKey(pei18N_CONTAINER_TYPE_UFM, eForm, peI18N_OBJECT_TYPE_CONTROL, _
                                         peI18N_TEXT_TYPE_CAPTION, cpIDsHandler.GetControlTypeAndFunction(oPage.Name))
                    If dctKeys.Exists(sKey) Then oPage.Caption = Me.GetText(sKey)
                    LocalizeControls oPage.Controls, eForm, dctKeys, dctSeen    '-- recurse into page
                Next

            Case Else
                'noop

        End Select

        '-- tooltip : optional, all types
        sKey = Me.SetI18nKey(pei18N_CONTAINER_TYPE_UFM, eForm, peI18N_OBJECT_TYPE_CONTROL, peI18N_TEXT_TYPE_TOOLTIP, sTAF)
        On Error Resume Next
        oCtrl.ControlTipText = Me.GetText(sKey)
        Err.Clear: On Error GoTo ErrH:

NextControl:
    Next

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsLocalizer.LocalizeControls", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : A localized text whose placeholders {1}, {2}... receive values : each language keepsits own word order
'-- Prerequisites : LocalizedStringsTable loaded
'-- Invoked       : mmodCustomRibbon>RCbLibraryGetLabel ; mxMapsGroupsListSheet>AppendCodeListVerdict,
'                   >CheckGroupsRows, >ControlGroupsList, >ControlGroupsMatrix, >GenerateGroupsListFromMatrix,
'                   >ReadGroupsListRows, >SaveGroupsListCopy, >StartGroupsListModification ;
'                   mxMapsLibraries>HideLibraryAfterEditing ; mxUfCtrlEventsHDataChoice>IsDataSheetAccepted ;
'                   ufTaxonomyNodePicker>ShowNode ; ufMapChoice>PreArmGroupsFromCatalogue
'-- Args          : sStringID - i18n key of the template
'                   vValues   - the values, {1} first
'-- Returns       : the text, every placeholder replaced
'-- N.B           : one pass, left to right : a value holding "{2}" is written as it is, never read again
'                   as a placeholder. A brace that does not close a number - "{x}", a lone "{" - is kept
'-- N.B           : a placeholder with no value raises : a template and its call that disagree are a bug,
'                   never a message to show with a hole in it
'----------------------------------------------------------
Public Function GetTextWith(ByVal sStringID As String, ParamArray vValues() As Variant) As String

    On Error GoTo ErrH:

Dim sTemplate   As String, sOut As String, sIndex As String
Dim lPos        As Long, lOpen As Long, lClose As Long, lIndex As Long, lCount As Long

    sTemplate = Me.GetText(sStringID)
    lCount = UBound(vValues) - LBound(vValues) + 1
    lPos = 1

    Do
        lOpen = InStr(lPos, sTemplate, "{")
        If lOpen = 0 Then Exit Do
        lClose = InStr(lOpen + 1, sTemplate, "}")
        If lClose = 0 Then Exit Do
        sIndex = Mid$(sTemplate, lOpen + 1, lClose - lOpen - 1)
        If Len(sIndex) > 0 And sIndex Like String(Len(sIndex), "#") Then
            lIndex = CLng(sIndex)
            If lIndex < 1 Or lIndex > lCount Then _
                Err.Raise peERR_ERRHDL_CODENBR_I18NPLACEHOLDERNOVALUE, "mxMapsLocalizer.GetTextWith", _
                    "Placeholder {" & lIndex & "} of '" & sStringID & "' has no value (" & lCount & " given)."
            sOut = sOut & Mid$(sTemplate, lPos, lOpen - lPos) & CStr(vValues(LBound(vValues) + lIndex - 1))
            lPos = lClose + 1
        Else
            sOut = sOut & Mid$(sTemplate, lPos, lOpen - lPos + 1)
            lPos = lOpen + 1
        End If
    Loop

    GetTextWith = sOut & Mid$(sTemplate, lPos)

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsLocalizer.GetTextWith", Err.Description, Erl

End Function


'--------------------------
' Languages
'--------------------------

'----------------------------------------------------------
'-- Purpose       : Native language name (endonym) for a numeric LCID, without any Win32
'                   call (Mac-portable). Keyed on the primary-language id (low 10 bits) so
'                   every sub-locale of a language maps to the same endonym. An unknown but
'                   valid code degrades to the code itself rather than raising.
'-- N.B           : every language of the libraries needs a case here : dist/scripts/dev/audit_i18n_content.py
'                   lists the ones with no name (sheet "Noms de langues")
'-- Prerequisites : none
'-- Invoked       : mmodCustomRibbon>RCbMxLanguageGetItemLabel, >RCbMapLanguageGetItemLabel ;
'                   mxMapsTranslationAuthoring>ControlTranslationMatrix ;
'                   ufAddNewGroupsMatrix>UserForm_Activate ; ufAddNewMapSource>UserForm_Activate
'-- Args          : sLangCode = language code (numeric LCID, e.g. "1036")
'-- Returns       : human-readable native language name
'----------------------------------------------------------
Public Function GetLanguageLabel(ByVal sLangCode As String) As String

    On Error GoTo ErrH:

Dim lPrimary As Long

    '-- The source's own language is not an LCID : its label is a localized string, and it is the
    '   only language label shown in the interface language instead of as an endonym
    If sLangCode = csLANG_SOURCE Then
        GetLanguageLabel = Me.GetText("PJT_MAPSLANG_OBJ_LBEL_SOURCELANGUAGE")
        Exit Function
    End If
    If Not IsNumeric(sLangCode) Then GetLanguageLabel = sLangCode: Exit Function

    '-- a primary id shared by several languages is named on the full LCID : 0x1A is Croatian, Serbian and Bosnian
    If CLng(sLangCode) = 1050 Then
        GetLanguageLabel = "hrvatski"
        Exit Function
    End If
    
        '-- English is offered in two spellings : the full LCID tells them apart. Any other English
    '   sub-locale keeps the bare endonym below
    Select Case CLng(sLangCode)
        Case 1033
            GetLanguageLabel = "English (US)"
            Exit Function
        Case 2057
            GetLanguageLabel = "English (UK)"
            Exit Function
    End Select

    lPrimary = CLng(sLangCode) And &H3FF& 'primary language id (endonym is sub-locale independent)
    Select Case lPrimary
        Case &H9&:  GetLanguageLabel = "English"
        Case &HC&:  GetLanguageLabel = "français"
        Case &H7&:  GetLanguageLabel = "Deutsch"
        Case &H10&: GetLanguageLabel = "italiano"
        Case &HA&:  GetLanguageLabel = "español"
        Case &H16&: GetLanguageLabel = "português"
        Case &H13&: GetLanguageLabel = "Nederlands"
        Case &H6&:  GetLanguageLabel = "dansk"
        Case &H1D&: GetLanguageLabel = "svenska"
        Case &H14&: GetLanguageLabel = "norsk"
        Case &HB&:  GetLanguageLabel = "suomi"
        Case &HE&:  GetLanguageLabel = "magyar"
        Case &H15&: GetLanguageLabel = "polski"
        Case &H5&:  GetLanguageLabel = ChrW(&H10D&) & "e" & ChrW(&H161&) & "tina"     'cestina : letters outside cp1252
        Case &H18&: GetLanguageLabel = "rom" & ChrW(&HE2&) & "n" & ChrW(&H103&)       'romana : letters outside cp1252
        Case &H2&:  GetLanguageLabel = "balgarski"                                    'Latin script, as the libraries write Bulgarian
        Case &H8&:  GetLanguageLabel = "ellinika"                                     'Latin script, as the libraries write Greek
        Case &H1F&: GetLanguageLabel = "Türkçe"
        Case &HF&:  GetLanguageLabel = "íslenska"
        Case Else:  GetLanguageLabel = sLangCode        'unknown-but-valid : show the code, never crash
    End Select

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsLocalizer.GetLanguageLabel", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : The languages the content is written in : the language columns of the translation
'                   matrices and of the code lists, in their order
'-- Prerequisites : none
'-- Invoked       : ufAddNewGroupsMatrix>UserForm_Activate ; ufAddNewMapSource>UserForm_Activate
'-- Returns       : 0-based array of LCID strings
'-- N.B           : not the interface languages (LocalizedStringsTable>ListsKeys) : a source or a groups
'                   list is written in its territory's language, which the interface may not speak
'----------------------------------------------------------
Public Function ContentLanguages() As Variant

    On Error GoTo ErrH:

    ContentLanguages = Split(csCONTENT_LANGUAGES, ThisWorkbook.PROJECTFIELDSPLITTER)

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsLocalizer.ContentLanguages", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : The languages a map can be drawn in - its own default plus everything its
'                   source offers
'-- Prerequisites : none (tolerant : Empty when the map has no source bound yet ; the map's own language
'                   alone when its source is out of reach, its library closed)
'-- Invoked       : mmodCustomRibbon>ActiveMapLanguages
'-- Args          : mxMp - the map
'-- Returns       : 0-based array of language codes, or Empty if none
'-- N.B           : a thin delegation on purpose. The answer depends on the source - its matrix
'                   and its code lists - never on the map, which only supplies the default. A map
'                   being drawn has not bound its source yet (the wizard fills a scratch wrapper,
'                   mxMaps>SourceSheetForNewMap), so asking through the map answered Empty there
'----------------------------------------------------------
Public Function GetMapAvailableLanguages(ByVal mxMp As mxMap) As Variant

    On Error GoTo ErrH:

    If mxMp Is Nothing Then Exit Function
    GetMapAvailableLanguages = GetSourceAvailableLanguages(mxMp.MapSourceSheet, mxMp.DefaultLanguage)
    '-- a source out of reach (its library closed) offers nothing : the map keeps its own language, and only it
    If IsEmpty(GetMapAvailableLanguages) And Len(mxMp.Language) > 0 Then GetMapAvailableLanguages = Array(mxMp.Language)

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsLocalizer.GetMapAvailableLanguages", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : The languages a source offers : the default given, every language column of
'                   its MapT matrix, and every language column of the code lists its levels
'                   declare - deduplicated, the default first
'-- Prerequisites : none (tolerant : Empty when the wrapper is Nothing or carries no identity)
'-- Invoked       : Me>GetMapAvailableLanguages ; ufMapChoice>FillLanguagesCombo
'-- Args          : mxSrcSht     - the source-sheet wrapper, bound to a map or not
'                   sDefaultLang - the language to put first ; the source's own when omitted
'-- Returns       : 0-based array of language codes, or Empty if none
'-- N.B           : never opens a file, it serves ribbon callbacks. The matrix is read in the source's own
'                   library, and only while that library is open : otherwise the native language alone is
'                   offered
'-- N.B           : the code lists are the third source : they hold the names of the territories, so a
'                   source whose matrix mentions no language can still be drawn in every language of its
'                   lists. Reading them costs one header row per space, never the codes
'----------------------------------------------------------
Public Function GetSourceAvailableLanguages( _
    ByVal mxSrcSht As mxMapSourceSheet, _
    Optional ByVal sDefaultLang As String = vbNullString) As Variant

    On Error GoTo ErrH:

Dim cTmp        As Collection
Dim dctSeen     As gpcDictionary
Dim oLibrary    As mxMapsLibrary
Dim asOut()     As String
Dim avLangs     As Variant
Dim asPairs()   As String, asPair() As String
Dim sTransCode  As String, sLang As String
Dim i           As Long, j As Long

    '-- tolerant reader : a wrapper carrying no identity (wizard embryo, half-loaded map) has
    '   no languages to offer
    If mxSrcSht Is Nothing Then Exit Function
    If Len(mxSrcSht.SourceSheetName) = 0 Then Exit Function

    Set cTmp = New Collection
    Set dctSeen = New gpcDictionary
    If Len(sDefaultLang) = 0 Then sDefaultLang = mxSrcSht.GetSettingsMapLanguage

'---- the default language first (always unique)
    If Len(sDefaultLang) > 0 Then
        cTmp.Add sDefaultLang
        dctSeen.Add sDefaultLang, True
    End If

'---- every language column of the MapT<serial> sheet linked to the source (line 1 = headers ;
'     cols 1-2 = KEY/KIND), only when the source's library is already open. Two copies of a
'     library share a UID : the first one discovered answers, so a closed first copy also leaves
'     the native language only
    Set oLibrary = ThisWorkbook.Maps.MapsLibraries.LibraryByUID(mxSrcSht.SourceLibraryUID)
    If Not oLibrary Is Nothing Then
        If oLibrary.IsOpen Then
            sTransCode = mxSrcSht.MapTranslationSheetCodeName
            avLangs = ThisWorkbook.Maps.MapsTranslationAuthoring.MatrixLanguages(oLibrary.UID, sTransCode)
        End If
    End If
    If IsArray(avLangs) Then 'Empty when the source has no translation matrix, or its library is closed
        For i = LBound(avLangs, 1) To UBound(avLangs, 1)
            sLang = CStr(avLangs(i))
            If Len(sLang) > 0 And Not dctSeen.Exists(sLang) Then
                cTmp.Add sLang
                dctSeen.Add sLang, True
            End If
        Next i
    End If

'---- every language column of the code lists the source's levels declare
    asPairs = Split(mxSrcSht.GetSettingsLevelCodeSpaces, ThisWorkbook.PROJECTFIELDSPLITTER)
    For i = LBound(asPairs) To UBound(asPairs)
        asPair = Split(asPairs(i), ThisWorkbook.PROJECTPAIRSPLITTER)
        If UBound(asPair) = 1 Then
            avLangs = ThisWorkbook.Maps.MapsCodeListsSheet.GetCodeListLanguages(asPair(1))
            If IsArray(avLangs) Then
                For j = LBound(avLangs, 1) To UBound(avLangs, 1)
                    sLang = CStr(avLangs(j))
                    If Len(sLang) > 0 And Not dctSeen.Exists(sLang) Then
                        cTmp.Add sLang
                        dctSeen.Add sLang, True
                    End If
                Next j
            End If
        End If
    Next i

'---- emits the unique codes as a 0-based string array
    If cTmp.Count = 0 Then Exit Function
    ReDim asOut(0 To cTmp.Count - 1)
    For i = 1 To cTmp.Count
        asOut(i - 1) = cTmp(i)
    Next i
    GetSourceAvailableLanguages = asOut

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsLocalizer.GetSourceAvailableLanguages", Err.Description, Erl

End Function


'--------------------------
' Map-source label translation (overlay from the MapT<serial> sheet)
'--------------------------

'----------------------------------------------------------
'-- Purpose       : Returns a map-item label translated to the target language from the MapT<serial> overlay (cached per sheet+language),
'                   or the default text if untranslated.
'-- Prerequisites : none (tolerant : falls back to vItemDfltTxt).
'-- Invoked       : mxMapsCodeSpacesSheet>Labels ; mxMapsGroupsListSheet>GetAvailableGroupsLists ;
'                   mxMapSourceSheet (3 procedures) ; mxMapsTaxonomyCoverage>BuildSourcesGroups ;
'                   mxMapsTaxonomySheet>GetNodeLabel ; mxSector>GetLabel ; mxSectorsGroup>GetLabel ;
'                   ufMapChoice>FillGroupsCombo
'-- Args          : oOwnerWorkbook         - workbook of the translated object (source, groups list, reference
'                                            sheet) : the matrix is looked for there and nowhere else
'                   sTranslatSheetCodeName - MapT/GrpT sheet codename, unique within that workbook only
'                   sTargetLang            - target language
'                   sItemKey               - map item key
'                   eTextType              - which label (long / short / level / ...)
'                   vItemDfltTxt           - fallback text
'-- Returns       : the translated text, or vItemDfltTxt
'----------------------------------------------------------
Public Function GetLocalizedMapItemText( _
    ByRef oOwnerWorkbook As Workbook, _
    ByVal sTranslatSheetCodeName As String, _
    ByVal sTargetLang As String, _
    ByVal sItemKey As String, _
    ByVal eTextType As peOBJ_MAPSRC_TXTTYPES, _
    ByVal vItemDfltTxt As Variant) As Variant

    On Error GoTo ErrH:

Dim sTargetSheetLangCacheKey As String
Dim sTextType                As String
    
    '-- no owner workbook, or no matrix : the native text
    If oOwnerWorkbook Is Nothing Or Len(sTranslatSheetCodeName) = 0 Then
        GetLocalizedMapItemText = vItemDfltTxt
        Exit Function
    End If

    sTextType = GetMapSourceTextType(eTextType)
    sTargetSheetLangCacheKey = _
        sTranslatSheetCodeName & ThisWorkbook.PROJECTFIELDSPLITTER & sTargetLang

    '-- a codename is unique within one workbook : the cache holds for that workbook only. Compared with Is,
    '   Excel hands back the same object for a workbook, and not on FullName, a COM call per label
    If csMapTransCacheKey = sTargetSheetLangCacheKey And coMapTransCacheWorkbook Is oOwnerWorkbook _
       And Not cdctMapSourceTranslations Is Nothing Then
        'Nothing
    Else
        Set cdctMapSourceTranslations = LoadMapTranslations(oOwnerWorkbook, sTranslatSheetCodeName, sTargetLang)
        csMapTransCacheKey = sTargetSheetLangCacheKey
        Set coMapTransCacheWorkbook = oOwnerWorkbook
    End If

    If cdctMapSourceTranslations.Exists(sItemKey & ThisWorkbook.PROJECTFIELDSPLITTER & sTextType) Then
        GetLocalizedMapItemText = cdctMapSourceTranslations(sItemKey & ThisWorkbook.PROJECTFIELDSPLITTER & sTextType)
    Else
        GetLocalizedMapItemText = vItemDfltTxt
    End If

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsLocalizer.GetLocalizedMapItemText", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Maps a peOBJ_MAPSRC_TXTTYPES member to its text-type token.
'-- Prerequisites : none
'-- Invoked       : Me>GetLocalizedMapItemText ; mxMapsGroupsListSheet>Get18nMatrixSheetArray ;
'                   mxMapSourceSheet>AddI18nMatrixRow
'-- Args          : eTextType - the text-type enum member
'-- Returns       : the text-type token ; raises on an unmapped type
'----------------------------------------------------------
Public Function GetMapSourceTextType(ByVal eTextType As peOBJ_MAPSRC_TXTTYPES) As String
    
    On Error GoTo ErrH:
    
    Select Case eTextType
        
        Case peOBJ_MAPSRC_TXTTYPE_LONGLABEL:             GetMapSourceTextType = "LongLabel"
        Case peOBJ_MAPSRC_TXTTYPE_SHORTLABEL:            GetMapSourceTextType = "ShortLabel"
        Case peOBJ_MAPSRC_TXTTYPE_LEVELLABEL:            GetMapSourceTextType = "LevelLabel"
        Case peOBJ_MAPSRC_TXTTYPE_LONGGROUPLABEL:        GetMapSourceTextType = "LongGroupLabel"
        Case peOBJ_MAPSRC_TXTTYPE_SHORTGROUPLABEL:       GetMapSourceTextType = "ShortGroupLabel"
        Case peOBJ_MAPSRC_TXTTYPE_GROUPSLISTTITLE:       GetMapSourceTextType = "GroupsListTitle"
        Case peOBJ_MAPSRC_TXTTYPE_METADATATEXT:          GetMapSourceTextType = "MetadataText"
        Case peOBJ_MAPSRC_TXTTYPE_TAXONOMYLABEL:         GetMapSourceTextType = "TaxonomyLabel"
        Case peOBJ_MAPSRC_TXTTYPE_CODESPACELABEL:        GetMapSourceTextType = "CodeSpaceLabel"
        Case peOBJ_MAPSRC_TXTTYPE_SECTORSTYPELABEL:     GetMapSourceTextType = "SectorsTypeLabel"
        Case peOBJ_MAPSRC_TXTTYPE_SECTORSTYPEUNITLABEL: GetMapSourceTextType = "SectorsTypeUnitLabel"
        
        Case Else
            Err.Raise peERR_ERRHDL_CODENBR_TEXTTYPEUNMAPPED, "mxMapsLocalizer.GetMapSourceTextType", _
                       "Unmapped map-source text type: " & eTextType
    End Select

    Exit Function
    
ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsLocalizer.GetMapSourceTextType", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Loads the MapT<serial> overlay for a target language into a dictionary keyed by "itemKey|textType".
'-- Prerequisites : none (tolerant : empty dict if the sheet is absent).
'-- Invoked       : Me>GetLocalizedMapItemText
'-- Args          : oOwnerWorkbook         - the workbook the matrix is looked for in
'                   sTranslatSheetCodeName - MapT/GrpT sheet codename
'                   sTargetLang            - target language column
'-- Returns       : a gpcDictionary of translations
'----------------------------------------------------------
Private Function LoadMapTranslations( _
    ByRef oOwnerWorkbook As Workbook, _
    ByVal sTranslatSheetCodeName As String, _
    ByVal sTargetLang As String) As gpcDictionary

    On Error GoTo ErrH:

Dim dctTmp      As gpcDictionary
Dim avEntries   As Variant
Dim sKey        As String
Dim i           As Long

    Set dctTmp = New gpcDictionary

    #If mxDEBUG Then
    '-- loads, and the distinct (workbook, sheet, language) triples behind them. The gap between
    '   the two is exactly what a multi-slot cache would save - the slot in
    '   GetLocalizedMapItemText holds one triple, so every alternation re-reads a whole sheet
    Dim sDbgKey As String
    plMatrixLoads = plMatrixLoads + 1
    If pdctMatrixKeys Is Nothing Then Set pdctMatrixKeys = New gpcDictionary
    sDbgKey = oOwnerWorkbook.Name & "|" & sTranslatSheetCodeName & "|" & sTargetLang
    If Not pdctMatrixKeys.Exists(sDbgKey) Then pdctMatrixKeys.Add sDbgKey, 0
    pdctMatrixKeys(sDbgKey) = pdctMatrixKeys(sDbgKey) + 1
    psMatrixSequence = psMatrixSequence & IIf(Len(psMatrixSequence) = 0, "", vbLf) & _
                       sTranslatSheetCodeName & "|" & sTargetLang
    #End If

    avEntries = ThisWorkbook.Maps.MapsTranslationAuthoring.MatrixEntries(oOwnerWorkbook, sTranslatSheetCodeName, sTargetLang)
    If IsArray(avEntries) Then
        For i = LBound(avEntries, 1) To UBound(avEntries, 1)
            sKey = CStr(avEntries(i, peFCT_TRNSMX_COLINDX_KEY)) & ThisWorkbook.PROJECTFIELDSPLITTER & _
                   CStr(avEntries(i, peFCT_TRNSMX_COLINDX_KIND))
            If Not dctTmp.Exists(sKey) Then dctTmp.Add sKey, avEntries(i, peFCT_TRNSMX_COLINDX_TEXT)
        Next i
    End If

    Set LoadMapTranslations = dctTmp

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsLocalizer.LoadMapTranslations", Err.Description, Erl

End Function


'--------------------------
' Localized_Strings editing
'--------------------------

'----------------------------------------------------------
'-- Purpose       : (Re)loads the i18n table from the add-in Localized_Strings sheet
'                   Direct sheet access (and not through mxMapsSheets) on purpose :
'                   runs from Class_Initialize, during mxMaps construction, when mxMapsSheets is not yet initialized
'-- Prerequisites : the Localized_Strings sheet exists in ThisWorkbook
'-- Invoked       : Me>Class_Initialize, >FinalizeLocalizedStrings
'----------------------------------------------------------
Private Sub LoadLocalizedStringsTable()

    On Error GoTo ErrH:

    Set cpLocalizedStringsTable = New gpcTable
    cpLocalizedStringsTable.FromSheet _
      ThisWorkbook.Sheets(csLOCALIZEDSTRINGSSHEETNAME).Cells(1, ciLOCALIZEDSTRINGSTABLE1STCOL), True, True

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsLocalizer.LoadLocalizedStringsTable", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Copies the i18n sheet into the visible workbook for editing
'-- Prerequisites : none
'-- Invoked       : mmodCustomRibbon>RCbShowLocalizedStrings
'-- Args          : none
'----------------------------------------------------------
Public Sub ShowLocalizedStringsForEditing()

    On Error GoTo ErrH:

Dim oVisibleWBk As Workbook

    Dim mxShtSwitchHold As mxMapsSheetSwitchByCodeHold
    Set mxShtSwitchHold = ThisWorkbook.Maps.BeginSheetSwitchByCodeHold

    Set oVisibleWBk = ActiveWorkbook

'---- Fails loud if already being edited
    If ThisWorkbook.Maps.MapsSheets.SheetExistsByName(oVisibleWBk, csLOCALIZEDSTRINGSSHEETNAME) Then _
            Err.Raise peERR_ERRHDL_CODENBR_STRINGSALREADYEDITED, "mxMapsLocalizer.ShowLocalizedStringsForEditing", _
                "'Localized_Strings' is already being edited."

'---- Copies the add-in sheet to the visible workbook, makes it visible
    ThisWorkbook.Maps.MapsSheets.CopySheetTo ThisWorkbook.Maps.MapsSheets.LocalizedStringsSheet, oVisibleWBk
    With oVisibleWBk.Sheets(csLOCALIZEDSTRINGSSHEETNAME)
        .Visible = xlSheetVisible
        .Activate
    End With

    MsgBox GetText("PJT_EDTMXSHT_MSG_TEXT_LOCSTREDIT"), vbInformation, GetText("PJT_EDTMXSHT_MSG_TITL_LOCSTREDIT")

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsLocalizer.ShowLocalizedStringsForEditing", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Replaces the add-in i18n sheet with the edited copy (preserving the codename), reloads the table and saves
'-- Prerequisites : an edited Localized_Strings copy is in ActiveWorkbook
'-- Invoked       : mmodCustomRibbon>RCbFinalizeLocalizedStrings
'-- Args          : none
'----------------------------------------------------------
Public Sub FinalizeLocalizedStrings()

    On Error GoTo ErrH:

Dim oVisibleWBk As Workbook

    Set oVisibleWBk = ActiveWorkbook
    
'---- Controls headers first
    Dim sDupHeader As String
    sDupHeader = DuplicateLocalizedStringsHeader(oVisibleWBk.Sheets(csLOCALIZEDSTRINGSSHEETNAME))
    If Len(sDupHeader) > 0 Then
        MsgBox GetText("PJT_EDTMXSHT_MSG_TEXT_LOCSTRDUPHEADER") & sDupHeader, _
               vbExclamation, GetText("PJT_EDTMXSHT_MSG_TITL_LOCSTRDUPHEADER")
        Exit Sub
    End If
    
'---- Adds new table to add-in
    With ThisWorkbook.Maps.MapsSheets
        .ReplaceSheetContents .LocalizedStringsSheet, .SetSheet(oVisibleWBk, csLOCALIZEDSTRINGSSHEETNAME)
        .DeleteSheet .SetSheet(oVisibleWBk, csLOCALIZEDSTRINGSSHEETNAME)
    End With
    
'---- Reloads LocalizedStrings table
    LoadLocalizedStringsTable
    
'---- Save xlam in order to persist LocalizedStrings table modifications
    ThisWorkbook.Maps.MapsSheets.SaveAddIn

    MsgBox GetText("PJT_EDTMXSHT_MSG_TEXT_LOCSTRFINALIZED"), vbInformation, GetText("PJT_EDTMXSHT_MSG_TITL_LOCSTRFINALIZED")

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsLocalizer.FinalizeLocalizedStrings", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : True if an editable Localized_Strings copy is present in ActiveWorkbook
'-- Prerequisites : none
'-- Invoked       : mmodCustomRibbon>RCbFinalizeLocalizedStringsGetVisible,
'                   >RCbShowLocalizedStringsGetEnabled
'-- Args          : none
'-- Returns       : True if being edited
'----------------------------------------------------------
Public Function IsLocalizedStringsBeingEdited() As Boolean

    On Error GoTo ErrH:

Dim ws As Worksheet

    If ActiveWorkbook Is Nothing Then Exit Function
    IsLocalizedStringsBeingEdited = ThisWorkbook.Maps.MapsSheets.SheetExistsByName(ActiveWorkbook, csLOCALIZEDSTRINGSSHEETNAME)

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsLocalizer.IsLocalizedStringsBeingEdited", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Returns the first duplicated language header (col 7+ up to
'                   the first empty, the run fmodRangesFunctions>LastRunColumn bounds), or "" if none.
'-- Prerequisites : none
'-- Invoked       : Me>FinalizeLocalizedStrings
'-- Args          : ws - the Localized_Strings sheet to check
'-- Returns       : the duplicated header, or ""
'----------------------------------------------------------
Private Function DuplicateLocalizedStringsHeader(ByVal ws As Worksheet) As String

    On Error GoTo ErrH:

Dim dctSeen         As gpcDictionary
Dim rFirstHeader    As Range
Dim lCol            As Long
Dim sHdr            As String

    Set dctSeen = New gpcDictionary
    Set rFirstHeader = ws.Cells(1, ciLOCALIZEDSTRINGSTABLE1STCOL + 1)   'languages from col 7 (col 6 = row key StringID)
    If CStr(rFirstHeader.Value2) = vbNullString Then Exit Function      'no language at all : nothing duplicated

    '-- the same run FromSheet loads : both go through fmodRangesFunctions>LastRunColumn
    For lCol = rFirstHeader.Column To fmodRangesFunctions.LastRunColumn(rFirstHeader)
        sHdr = CStr(ws.Cells(1, lCol).Value2)
        If dctSeen.Exists(sHdr) Then
            DuplicateLocalizedStringsHeader = sHdr
            Exit Function
        End If
        dctSeen.Add sHdr, True
    Next lCol

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsLocalizer.DuplicateLocalizedStringsHeader", Err.Description, Erl

End Function


'----------------------------------------------------------
' Events (Class)
'----------------------------------------------------------

Private Sub Class_Initialize()

    On Error GoTo ErrH:
    
    Set cpIDsHandler = New mxMapIDsHandler
    LoadLocalizedStringsTable
    
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsLocalizer.Class_Initialize", Err.Description, Erl

End Sub

