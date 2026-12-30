VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "mxMapsCodeSpacesSheet"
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
' Class name    : mxMapsCodeSpacesSheet
' Hierarchy     : ThisWorkbook > mxMaps > mxMapsCodeSpacesSheet
' Purpose       : Owns the reference data : what a code space codes, who issues it, how long
'                 its codes are, which space it nests in - and, per territory, the sectors types
'                 and the spaces coding each of them. A territory is a class-1 node of the maps
'                 taxonomy, empty for the world.
'                 The three sheets it reads - Maps_CodeSpaces, Maps_SectorsTypes and their
'                 translation matrix - live in the reference library
' Depends on    : mxMaps, mxMapsLibraries, mxMapsLocalizer, mxMapsTaxonomySheet, mxMapIDsHandler,
'                 gpcDictionary, fmodArraysFunctions, fmodRangesFunctions
'
'------------------------------------------------------------------------------


'--------------------------------------
' Enumerations
'--------------------------------------
' Private Enum ceRNG_CDSPCS_COL                                                         : Maps_CodeSpaces columns
' Private Enum ceRNG_SCTTYP_COL                                                         : Maps_SectorsTypes columns
' Private Enum ceRNG_CDSPDC_ROW                                                         : rows of both sheets
'--------------------------------------

'--------------------------------------
' Properties
'--------------------------------------
' CodeSpacesSheet                       Worksheet                           Read-Only   : the Maps_CodeSpaces sheet (fails loud if missing)
' SectorsTypesSheet                    Worksheet                            Read-Only   : the Maps_SectorsTypes sheet (fails loud if missing)
'--------------------------------------

'--------------------------------------
' Methods
'--------------------------------------
' === Code spaces ===
' Public  CodeSpaceExists               (ByVal sCodeSpace As String) As Boolean         : True if the reference data declares the space
' Public  GetCodeSpaceLabel             (ByVal sCodeSpace As String, _
'                                        Optional ByVal sLang As String) As String      : localized label ; "" for an unknown space
' Public  GetCodeLengthMin              (ByVal sCodeSpace As String) As Long            : shortest code the space allows
' Public  GetCodeLengthMax              (ByVal sCodeSpace As String) As Long            : longest code the space allows
' Public  GetParentCodeSpace            (ByVal sCodeSpace As String) As String          : the space its codes nest in ; "" when none
' Public  GetCodeSpaces                 () As Collection                                : every declared space, sorted
' Public  GetCodeSpaceSectorsTypes      (ByVal sCodeSpace As String) As Collection      : the sectors types the space codes
' Public  UnknownCodeSpacesOf           (ByVal sDeclaration As String) As String        : the spaces a declaration names that the reference data lack
'
' === sectors types ===
' Public  GetSectorsTypes              (ByVal sTerritoryNodeID As String) As Collection : a territory's sectors types, display order
' Public  GetSectorsTypeLabel          (ByVal sSectorsType As String, _
'                                        Optional ByVal sLang As String) As String      : localized label ; "" for an unknown type
' Public  GetSectorsTypeTerritory      (ByVal sSectorsType As String) As String       : its territory node ID ; "" for the world
' Public  GetSectorsTypeCodeSpaces     (ByVal sSectorsType As String) As Collection   : the spaces coding it, most usual first
' Public  GetSectorsTypeUnitLabel      (ByVal sSectorsType As String, _
'                                        Optional ByVal sLang As String) As String      : localized unit label (singular) ; "" for an unknown type
' Public  GetSectorsTypeForTerritory   (ByVal sCodeSpace As String, _
'                                        ByVal sMapTerritory As String) As String       : the type naming a level of that space on that map ; raises on a tie
' Public  GroupsCodeSpaceCandidates    (ByVal sTerritoryNodeID As String, _
'                                       ByVal sSectorsSpace As String) As Collection    : the sensible groups code spaces over a level, by territory
'
' === Cache ===
' Public  ClearCache                    ()                                              : drops every cache (after editing the sheets)
' Private LoadReferenceSheets           ()                                              : reads and validates both sheets
' Private Labels                        (ByVal sLang As String) As gpcDictionary        : the label cache of one language
' Private InsertByOrder                 (ByVal cTypes As Collection, _
'                                        ByVal sSectorsType As String, _
'                                        ByVal lOrder As Long)                          : inserts a type at its display rank
' Private CopyOf                        (ByVal cSource As Collection) As Collection     : a copy, so that no caller edits the cache
' Private SpaceKey                      (ByVal sCodeSpace As String) As String          : normalized key of a space that must exist
' Private TypeKey                       (ByVal sSectorsType As String) As String       : normalized key of a type that must exist
' Private RaiseInvalid                  (ByVal sWhat As String)                         : raises the reference data data fault
'--------------------------------------

Option Explicit

'----- Class instance
Private cdctSpaces                      As gpcDictionary    'code space -> row array (ceRNG_CDSPCS_COL)
Private cdctTypes                       As gpcDictionary    'sectors type -> row array (ceRNG_SCTTYP_COL)
Private cdctTypeSpaces                  As gpcDictionary    'sectors type -> Collection of code spaces, cell order
Private cdctSpaceTypes                  As gpcDictionary    'code space -> Collection of sectors types
Private cdctTerritoryTypes              As gpcDictionary    'territory -> Collection of sectors types, display order
Private cdctLabels                      As gpcDictionary    'labels of one language : kind prefix & key -> label
Private csLabelsLang                    As String           'the language cdctLabels holds

'----- Class constants
Private Const csCODENAME_CODESPACES     As String = "MapsCodeSpaces"
Private Const csCODENAME_SECTORSTYPES   As String = "MapsSectorsTypes"
Private Const _
    csCODENAME_SECTORSTYPESTRANSLATION  As String = "MapsSectorsTypesTranslation"

Private Const csTERRITORY_WORLD         As String = "*"     'internal key of an empty territory cell : the world
Private Const csLABELKEY_SPACE          As String = "S|"    'label cache prefixes : a space and a type may share a key
Private Const csLABELKEY_TYPE           As String = "T|"
Private Const csLABELKEY_UNIT           As String = "U|"    'a type's unit label, beside its label

'----- Class enumerations
'-- Columns of Maps_CodeSpaces. Explicit numbering : the range starts at column A, so the array
'   column indexes coincide with these values
Private Enum ceRNG_CDSPCS_COL
    ceRNG_CDSPCS_COL_CODESPACE = 1          'col A : the token
    ceRNG_CDSPCS_COL_LABEL = 2              'col B : native (English) label
    ceRNG_CDSPCS_COL_ISSUER = 3             'col C : issuing authority
    ceRNG_CDSPCS_COL_VERSION = 4            'col D : version ; empty when unversioned
    ceRNG_CDSPCS_COL_LENGTHMIN = 5          'col E : shortest code
    ceRNG_CDSPCS_COL_LENGTHMAX = 6          'col F : longest code
    ceRNG_CDSPCS_COL_PARENT = 7             'col G : the space every code nests in, by definition
    ceRNG_CDSPCS_COL_WIKIDATA = 8           'col H : Wikidata property of the identifier
    ceRNG_CDSPCS_COL_REFERENCE = 9          'col I : reference URL
End Enum

'-- Columns of Maps_SectorsTypes, same rule
Private Enum ceRNG_SCTTYP_COL
    ceRNG_SCTTYP_COL_KEY = 1                'col A : sectors type key, unique across territories
    ceRNG_SCTTYP_COL_TERRITORY = 2          'col B : class-1 taxonomy node ID ; empty = the world
    ceRNG_SCTTYP_COL_LABEL = 3              'col C : native label, plural, in the territory's own language (English for WORLD / EUROPE)
    ceRNG_SCTTYP_COL_ORDER = 4              'col D : display order within the territory, coarse to fine
    ceRNG_SCTTYP_COL_CODESPACES = 5         'col E : the spaces coding it, "A|B", most usual first
    ceRNG_SCTTYP_COL_UNITLABEL = 6          'col F : native unit label, singular, same language as col C
End Enum

Private Enum ceRNG_CDSPDC_ROW
    ceRNG_CDSPDC_ROW_HEADER = 1
    ceRNG_CDSPDC_ROW_FIRSTDATA = 2
End Enum


'----------------------------------------------------------
' Properties
'----------------------------------------------------------

''''''''''''''
' CodeSpacesSheet
''''''''''''''
Public Property Get CodeSpacesSheet() As Worksheet
    On Error GoTo ErrH:
    Set CodeSpacesSheet = _
        ThisWorkbook.Maps.MapsLibraries.RequiredSheetByCodeName(csCODENAME_CODESPACES, peOBJ_MXTPES_LIBROLE_REFERENCE)
    Exit Property
ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsCodeSpacesSheet.CodeSpacesSheet", Err.Description, Erl
End Property

''''''''''''''
' SectorsTypesSheet
''''''''''''''
Public Property Get SectorsTypesSheet() As Worksheet
    On Error GoTo ErrH:
    Set SectorsTypesSheet = _
        ThisWorkbook.Maps.MapsLibraries.RequiredSheetByCodeName(csCODENAME_SECTORSTYPES, peOBJ_MXTPES_LIBROLE_REFERENCE)
    Exit Property
ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsCodeSpacesSheet.SectorsTypesSheet", Err.Description, Erl
End Property


'----------------------------------------------------------
' Methods
'----------------------------------------------------------

'--------------------------
' Code spaces
'--------------------------

'----------------------------------------------------------
'-- Purpose       : True if the reference data declares the code space
'-- Prerequisites : none - loads the reference data if needed
'-- Invoked       : mxMapsCodeListsSheet>LoadCodeLists ; mxMapsGroupsListSheet>CheckGroupsRows ;
'                   ufMapsInfos>PopulateCodeSpaceTree ; xdevProjectObjectsTests>xdevProbeCodeSpaces
'-- Args          : sCodeSpace - the token, compared upper case like every declaration reader does
'----------------------------------------------------------
Public Function CodeSpaceExists(ByVal sCodeSpace As String) As Boolean

    On Error GoTo ErrH:

    If cdctSpaces Is Nothing Then LoadReferenceSheets
    CodeSpaceExists = cdctSpaces.Exists(UCase$(Trim$(sCodeSpace)))

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsCodeSpacesSheet.CodeSpaceExists", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : The label of a code space in the target language, falling back to the native
'                   label of the sheet
'-- Prerequisites : none (tolerant : an unknown space yields an empty string, like GetNodeLabel)
'-- Invoked       : ufMapsInfos>AddCodeSpaceTypeNode ; ufSourceCodeSpaces>FillLevel ;
'                   xdevProjectObjectsTests>xdevProbeCodeSpaces
'-- Args          : sCodeSpace - the token
'                   sLang      - target language ; defaults to the UI language
'----------------------------------------------------------
Public Function GetCodeSpaceLabel(ByVal sCodeSpace As String, Optional ByVal sLang As String) As String

    On Error GoTo ErrH:

    If cdctSpaces Is Nothing Then LoadReferenceSheets
    sCodeSpace = UCase$(Trim$(sCodeSpace))
    If Not cdctSpaces.Exists(sCodeSpace) Then Exit Function
    GetCodeSpaceLabel = Labels(sLang).Item(csLABELKEY_SPACE & sCodeSpace)

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsCodeSpacesSheet.GetCodeSpaceLabel", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : The shortest code the space allows
'-- Prerequisites : the space exists : an unknown space raises (CodeSpaceExists first)
'-- Invoked       : mxMapSourceSheet>ControlNewMapSourceSheet ; mxMapsCodeListsSheet>DetectCodeSpaces,
'                   >LoadCodeLists ; mxMapsGroupsListSheet>CheckGroupsRows ; ufSourceCodeSpaces>FillLevel ;
'                   xdevProjectObjectsTests>xdevProbeCodeSpaces
'-- Args          : sCodeSpace - the token
'----------------------------------------------------------
Public Function GetCodeLengthMin(ByVal sCodeSpace As String) As Long

    On Error GoTo ErrH:

Dim avRow() As Variant
Dim sKey    As String

    sKey = SpaceKey(sCodeSpace)
    avRow = cdctSpaces.Item(sKey)
    GetCodeLengthMin = CLng(avRow(ceRNG_CDSPCS_COL_LENGTHMIN))

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsCodeSpacesSheet.GetCodeLengthMin", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : The longest code the space allows
'-- Prerequisites : the space exists : an unknown space raises (CodeSpaceExists first)
'-- Invoked       : mxMapSourceSheet>ControlNewMapSourceSheet ; mxMapsCodeListsSheet>DetectCodeSpaces,
'                   >LoadCodeLists ; mxMapsGroupsListSheet>CheckGroupsRows ; ufSourceCodeSpaces>FillLevel ;
'                   xdevProjectObjectsTests>xdevProbeCodeSpaces
'-- Args          : sCodeSpace - the token
'----------------------------------------------------------
Public Function GetCodeLengthMax(ByVal sCodeSpace As String) As Long

    On Error GoTo ErrH:

Dim avRow() As Variant
Dim sKey    As String

    sKey = SpaceKey(sCodeSpace)
    avRow = cdctSpaces.Item(sKey)
    GetCodeLengthMax = CLng(avRow(ceRNG_CDSPCS_COL_LENGTHMAX))

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsCodeSpacesSheet.GetCodeLengthMax", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : The space whose codes this space's codes nest in, when the nesting holds by definition
'                   (NUTS level n in level n-1, French municipality in department)
'-- Prerequisites : the space exists : an unknown space raises (CodeSpaceExists first)
'-- Invoked       : xdevProjectObjectsTests>xdevProbeCodeSpaces
'-- Args          : sCodeSpace - the token
'-- Returns       : the parent token ; empty when the space nests in none
'-- N.B           : no caller in the product yet : the nesting is meant for the parent code of a code, and
'                   for sources composed of several others
'----------------------------------------------------------
Public Function GetParentCodeSpace(ByVal sCodeSpace As String) As String

    On Error GoTo ErrH:

Dim avRow() As Variant
Dim sKey    As String

    sKey = SpaceKey(sCodeSpace)
    avRow = cdctSpaces.Item(sKey)
    GetParentCodeSpace = CStr(avRow(ceRNG_CDSPCS_COL_PARENT))

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsCodeSpacesSheet.GetParentCodeSpace", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Every code space the reference data declare, sorted
'-- Prerequisites : none - loads the reference data if needed
'-- Invoked       : ufAddNewGroupsMatrix>UserForm_Activate ; ufSourceCodeSpaces>FillLevel ;
'                   xdevProjectObjectsTests>xdevProbeCodeSpaces
'-- Returns       : a Collection of tokens
'----------------------------------------------------------
Public Function GetCodeSpaces() As Collection

    On Error GoTo ErrH:

Dim asOut()     As Variant
Dim vKey        As Variant
Dim i           As Long

    If cdctSpaces Is Nothing Then LoadReferenceSheets
    Set GetCodeSpaces = New Collection
    If cdctSpaces.Count = 0 Then Exit Function

    ReDim asOut(1 To cdctSpaces.Count)
    For Each vKey In cdctSpaces.Keys
        i = i + 1
        asOut(i) = CStr(vKey)
    Next vKey
    fmodArraysFunctions.Sort asOut, LBound(asOut), UBound(asOut)
    For i = LBound(asOut) To UBound(asOut)
        GetCodeSpaces.Add asOut(i)
    Next i

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsCodeSpacesSheet.GetCodeSpaces", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : The sectors types a code space codes - one space may serve several territories
'                   (NUTS 3 codes the regions of Europe and the departments of France)
'-- Prerequisites : the space exists : an unknown space raises (CodeSpaceExists first)
'-- Invoked       : Me>GetSectorsTypeForTerritory ; ufMapsInfos>PopulateCodeSpaceTree ; xdevProjectObjectsTests>xdevProbeCodeSpaces
'-- Args          : sCodeSpace - the token
'-- Returns       : a Collection of sectors type keys ; empty when no type cites the space
'----------------------------------------------------------
Public Function GetCodeSpaceSectorsTypes(ByVal sCodeSpace As String) As Collection

    On Error GoTo ErrH:

Dim sKey As String

    sKey = SpaceKey(sCodeSpace)
    Set GetCodeSpaceSectorsTypes = CopyOf(cdctSpaceTypes.Item(sKey))

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsCodeSpacesSheet.GetCodeSpaceSectorsTypes", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : The code spaces a declaration names that the reference data does not declare. A
'                   declaration is a list of "<left>=<code space>" pairs : "<level>=<space>" on a
'                   source, "<column header>=<space>" on a groups list
'-- Prerequisites : none - loads the reference data if needed
'-- Invoked       : mxMapSourceSheet>ControlNewMapSourceSheet ; xdevImportSVG>BuildSourceFromGeoJson ;
'                   xdevProjectObjectsTests>xdevProbeCodeSpaces
'-- Args          : sDeclaration - the raw declaration ; empty declares nothing
'-- Returns       : the unknown spaces, upper case, ", "-separated ; empty when every space is known
'-- N.B           : a malformed pair raises peERR_ERRHDL_CODENBR_CODESPACEMALFORMED. Twin parse of the
'                   declaration readers (mxMapSourceSheet>GetSettingsCodeSpaceOfLevel,
'                   mxMapsGroupsListSheet>GroupsListKeyColumnHeader) : the scripted import checks
'                   before the declaration is written to any sheet, so it cannot go through them
'----------------------------------------------------------
Public Function UnknownCodeSpacesOf(ByVal sDeclaration As String) As String

    On Error GoTo ErrH:

Dim asPairs()   As String
Dim asPair()    As String
Dim sSpace      As String, sOut As String
Dim i           As Long

    If cdctSpaces Is Nothing Then LoadReferenceSheets
    If Len(Trim$(sDeclaration)) = 0 Then Exit Function

    asPairs = Split(sDeclaration, ThisWorkbook.PROJECTFIELDSPLITTER)
    For i = LBound(asPairs) To UBound(asPairs)
        If Len(Trim$(asPairs(i))) > 0 Then
            asPair = Split(asPairs(i), ThisWorkbook.PROJECTPAIRSPLITTER)
            If UBound(asPair) <> 1 Then _
                Err.Raise peERR_ERRHDL_CODENBR_CODESPACEMALFORMED, "mxMapsCodeSpacesSheet.UnknownCodeSpacesOf", _
                    "Malformed code-space declaration : '" & asPairs(i) & "' (expected <left>" & _
                    ThisWorkbook.PROJECTPAIRSPLITTER & "<code space>)."
            sSpace = UCase$(Trim$(asPair(1)))
            If Not cdctSpaces.Exists(sSpace) Then _
                sOut = sOut & IIf(Len(sOut) > 0, ", ", vbNullString) & sSpace
        End If
    Next i

    UnknownCodeSpacesOf = sOut

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsCodeSpacesSheet.UnknownCodeSpacesOf", Err.Description, Erl

End Function


'--------------------------
' sectors types
'--------------------------

'----------------------------------------------------------
'-- Purpose       : The sectors types of a territory, in display order
'-- Prerequisites : none (tolerant : a territory the reference data does not describe has no type)
'-- Invoked       : ufMapsInfos>AddCodeSpaceTerritoryNode, >PopulateCodeSpaceTree ;
'                   xdevProjectObjectsTests>xdevProbeCodeSpaces
'-- Args          : sTerritoryNodeID - a class-1 taxonomy node ID ; empty = the world
'-- Returns       : a Collection of sectors type keys
'----------------------------------------------------------
Public Function GetSectorsTypes(ByVal sTerritoryNodeID As String) As Collection

    On Error GoTo ErrH:

Dim sTerritory As String

    If cdctSpaces Is Nothing Then LoadReferenceSheets
    sTerritory = Trim$(sTerritoryNodeID)
    If Len(sTerritory) = 0 Then sTerritory = csTERRITORY_WORLD

    If cdctTerritoryTypes.Exists(sTerritory) Then
        Set GetSectorsTypes = CopyOf(cdctTerritoryTypes.Item(sTerritory))
    Else
        Set GetSectorsTypes = New Collection
    End If

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsCodeSpacesSheet.GetSectorsTypes", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : The label of a sectors type in the target language, falling back to the native
'                   label of the sheet
'-- Prerequisites : none (tolerant : an unknown type yields an empty string)
'-- Invoked       : ufMapsInfos>AddCodeSpaceTypeNode ; xdevProjectObjectsTests>xdevProbeCodeSpaces
'-- Args          : sSectorsType - the key
'                   sLang         - target language ; defaults to the UI language
'----------------------------------------------------------
Public Function GetSectorsTypeLabel(ByVal sSectorsType As String, Optional ByVal sLang As String) As String

    On Error GoTo ErrH:

    If cdctSpaces Is Nothing Then LoadReferenceSheets
    sSectorsType = UCase$(Trim$(sSectorsType))
    If Not cdctTypes.Exists(sSectorsType) Then Exit Function
    GetSectorsTypeLabel = Labels(sLang).Item(csLABELKEY_TYPE & sSectorsType)

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsCodeSpacesSheet.GetSectorsTypeLabel", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : The territory a sectors type belongs to
'-- Prerequisites : the type exists : an unknown type raises
'-- Invoked       : Me>GetSectorsTypeForTerritory ; ufMapsInfos>PopulateCodeSpaceTree ; xdevProjectObjectsTests>xdevProbeCodeSpaces
'-- Args          : sSectorsType - the key
'-- Returns       : its class-1 taxonomy node ID ; empty for a world-wide type
'----------------------------------------------------------
Public Function GetSectorsTypeTerritory(ByVal sSectorsType As String) As String

    On Error GoTo ErrH:

Dim avRow() As Variant
Dim sKey    As String

    sKey = TypeKey(sSectorsType)
    avRow = cdctTypes.Item(sKey)
    If CStr(avRow(ceRNG_SCTTYP_COL_TERRITORY)) <> csTERRITORY_WORLD Then _
        GetSectorsTypeTerritory = CStr(avRow(ceRNG_SCTTYP_COL_TERRITORY))

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsCodeSpacesSheet.GetSectorsTypeTerritory", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : The code spaces a sectors type is coded by - the same units, coded several ways
'-- Prerequisites : the type exists : an unknown type raises
'-- Invoked       : ufMapsInfos>PopulateCodeSpaceTree ; xdevProjectObjectsTests>xdevProbeCodeSpaces
'-- Args          : sSectorsType - the key
'-- Returns       : a Collection of tokens, most usual first (the cell order)
'----------------------------------------------------------
Public Function GetSectorsTypeCodeSpaces(ByVal sSectorsType As String) As Collection

    On Error GoTo ErrH:

Dim sKey As String

    sKey = TypeKey(sSectorsType)
    Set GetSectorsTypeCodeSpaces = CopyOf(cdctTypeSpaces.Item(sKey))

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsCodeSpacesSheet.GetSectorsTypeCodeSpaces", Err.Description, Erl

End Function


'----------------------------------------------------------
'-- Purpose       : The unit label of a sectors type - its singular form ("Commune", "Bundesland") -
'                   in the target language, falling back to the native unit label of the sheet
'-- Prerequisites : none (tolerant : an unknown type yields an empty string, like GetSectorsTypeLabel)
'-- Invoked       : mxMapSourceSheet>GetLevelTitle
'-- Args          : sSectorsType - the key
'                   sLang         - target language ; defaults to the UI language
'-- N.B           : the singular names one unit and titles a map level ; the plural label names the
'                   catalogue's tree
'----------------------------------------------------------
Public Function GetSectorsTypeUnitLabel(ByVal sSectorsType As String, Optional ByVal sLang As String) As String

    On Error GoTo ErrH:

    If cdctSpaces Is Nothing Then LoadReferenceSheets
    sSectorsType = UCase$(Trim$(sSectorsType))
    If Not cdctTypes.Exists(sSectorsType) Then Exit Function
    GetSectorsTypeUnitLabel = Labels(sLang).Item(csLABELKEY_UNIT & sSectorsType)

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsCodeSpacesSheet.GetSectorsTypeUnitLabel", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : The sectors type that names a map level : among the types citing the level's
'                   code space, the one whose territory contains the map's territory (the world, the
'                   map's own node, or one of its ancestors), the deepest one winning
'-- Prerequisites : the space exists : an unknown space raises (SpaceKey)
'-- Invoked       : mxMapSourceSheet>GetLevelTitle
'-- Args          : sCodeSpace    - the code space of the level
'                   sMapTerritory - the map's taxonomy node ID ; empty = a world-wide map
'-- Returns       : a sectors type key ; empty when no type's territory contains the map's
'-- N.B           : a tie at the best depth raises peERR_ERRHDL_CODENBR_SCTRSTYPEAMBIGUOUS, never settled by
'                   picking the first one : ISO 3166-2 codes several unit kinds in a dozen countries
'                   (Belgium : regions and provinces) and the space alone cannot tell them apart.
'                   See @d#1.025 (Sector types), the tie-break rule
'----------------------------------------------------------
Public Function GetSectorsTypeForTerritory( _
    ByVal sCodeSpace As String, _
    ByVal sMapTerritory As String) As String

    On Error GoTo ErrH:

Dim dctAncestry As gpcDictionary
Dim vNode       As Variant, vType As Variant
Dim sTerritory  As String, sBest As String
Dim lDepth      As Long, lBest As Long
Dim bTie        As Boolean

'---- The map's own node and its ancestors ; the world is handled apart, it contains every map
    sMapTerritory = Trim$(sMapTerritory)
    Set dctAncestry = New gpcDictionary
    If Len(sMapTerritory) > 0 Then
        dctAncestry.Add sMapTerritory, True
        For Each vNode In ThisWorkbook.Maps.MapsTaxonomySheet.GetNodeAncestors(sMapTerritory)
            dctAncestry.Add CStr(vNode), True
        Next vNode
    End If

'---- The deepest containing type wins ; a tie at the best depth is remembered, not broken
    lBest = -1
    For Each vType In Me.GetCodeSpaceSectorsTypes(sCodeSpace)
        sTerritory = Me.GetSectorsTypeTerritory(CStr(vType))
        If Len(sTerritory) = 0 Then
            lDepth = 0
        ElseIf dctAncestry.Exists(sTerritory) Then
            lDepth = UBound(Split(sTerritory, ThisWorkbook.PROJECTFIELDSPLITTER)) + 1
        Else
            lDepth = -1                                      'another territory : out
        End If
        If lDepth > lBest Then
            sBest = CStr(vType): lBest = lDepth: bTie = False
        ElseIf lDepth = lBest And lDepth >= 0 Then
            bTie = True
        End If
    Next vType

    If bTie Then Err.Raise peERR_ERRHDL_CODENBR_SCTRSTYPEAMBIGUOUS, "mxMapsCodeSpacesSheet.GetSectorsTypeForTerritory", _
        "Code space '" & sCodeSpace & "' names several sectors types for territory '" & sMapTerritory & "'"
    GetSectorsTypeForTerritory = sBest

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsCodeSpacesSheet.GetSectorsTypeForTerritory", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : The code spaces a groups list over one source level may sensibly declare for its
'                   groups : the spaces of the sectors types of the source's territory and of every
'                   territory containing it, coarser than the level - closest territory first
'-- Prerequisites : none
'-- Invoked       : ufAddNewGroupsMatrix>RefreshLevelCodeSpaces
'-- Args          : sTerritoryNodeID - the source's taxonomy node (materialized path) ; "" = none
'                   sSectorsSpace    - the code space of the level being grouped
'-- Returns       : a Collection of code spaces, closest territory first, display order within one ;
'                   empty when the source carries no node
'-- N.B           : by territory, not by nomenclature : the French departments may be grouped on the
'                   French regions as Insee, the French statistics institute, codes them (FR-INSEE-REG),
'                   but also on NUTS 2, the EU's statistical regions, and over them by Europe or by the
'                   world
'-- N.B           : "coarser" : in a territory that has a type coded by the level's space, only the types
'                   before it in display order are kept ; the spaces at its rank or finer are too fine
'                   here and in every wider territory. A territory without such a type keeps all
'----------------------------------------------------------
Public Function GroupsCodeSpaceCandidates(ByVal sTerritoryNodeID As String, _
                                          ByVal sSectorsSpace As String) As Collection

    On Error GoTo ErrH:

Dim cOut        As Collection, cNodes As Collection, cTypes As Collection
Dim dctSeen     As gpcDictionary, dctTooFine As gpcDictionary
Dim vNode       As Variant, vType As Variant, vSpace As Variant
Dim sNode       As String, sSectors As String, sSpace As String
Dim lCut        As Long, i As Long

    Set cOut = New Collection
    Set GroupsCodeSpaceCandidates = cOut
    sNode = Trim$(sTerritoryNodeID)
    If Len(sNode) = 0 Then Exit Function
    sSectors = UCase$(Trim$(sSectorsSpace))

'---- the territories, closest first : the node itself, then its ancestors from the nearest up
    Set cNodes = TerritoryAndAncestors(sNode)
    
    Set dctSeen = New gpcDictionary
    Set dctTooFine = New gpcDictionary
    For Each vNode In cNodes
        Set cTypes = Me.GetSectorsTypes(CStr(vNode))

        '-- the level's rank in this territory : the first type its space codes ; 0 = none here
        lCut = 0
        i = 0
        For Each vType In cTypes
            i = i + 1
            For Each vSpace In Me.GetSectorsTypeCodeSpaces(CStr(vType))
                If CStr(vSpace) = sSectors Then lCut = i: Exit For
            Next vSpace
            If lCut > 0 Then Exit For
        Next vType

        '-- at that rank or finer : too fine, here and in every wider territory
        If lCut > 0 Then
            i = 0
            For Each vType In cTypes
                i = i + 1
                If i >= lCut Then
                    For Each vSpace In Me.GetSectorsTypeCodeSpaces(CStr(vType))
                        If Not dctTooFine.Exists(CStr(vSpace)) Then dctTooFine.Add CStr(vSpace), Empty
                    Next vSpace
                End If
            Next vType
        End If

        '-- coarser : kept, once, never the level's own space
        i = 0
        For Each vType In cTypes
            i = i + 1
            If lCut = 0 Or i < lCut Then
                For Each vSpace In Me.GetSectorsTypeCodeSpaces(CStr(vType))
                    sSpace = CStr(vSpace)
                    If sSpace <> sSectors And Not dctTooFine.Exists(sSpace) And Not dctSeen.Exists(sSpace) Then
                        dctSeen.Add sSpace, Empty
                        cOut.Add sSpace
                    End If
                Next vSpace
            End If
        Next vType
    Next vNode

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsCodeSpacesSheet.GroupsCodeSpaceCandidates", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : The territory a code space is found in, seen from a source's node : the node itself,
'                   or its nearest ancestor, that has a sectors type coded by the space
'-- Prerequisites : none
'-- Invoked       : mxMapsGroupsListSheet>CreateGroupsMatrixSheet
'-- Args          : sTerritoryNodeID - the source's taxonomy node (materialized path) ; "" = none
'                   sCodeSpace       - the code space
'-- Returns       : the node ID ; "" when no territory on the way has it (a typed space, a source
'                   without a node)
'-- N.B           : the same walk as Me>GroupsCodeSpaceCandidates (Me>TerritoryAndAncestors) : a space the
'                   form offered is found in the very territory that offered it, where its groups are
'                   filed in the maps catalogue
'----------------------------------------------------------
Public Function CodeSpaceTerritory(ByVal sTerritoryNodeID As String, ByVal sCodeSpace As String) As String

    On Error GoTo ErrH:

Dim vNode   As Variant, vType As Variant, vSpace As Variant
Dim sSpace  As String

    sSpace = UCase$(Trim$(sCodeSpace))
    If Len(sSpace) = 0 Then Exit Function

    For Each vNode In TerritoryAndAncestors(sTerritoryNodeID)
        For Each vType In Me.GetSectorsTypes(CStr(vNode))
            For Each vSpace In Me.GetSectorsTypeCodeSpaces(CStr(vType))
                If UCase$(CStr(vSpace)) = sSpace Then
                    CodeSpaceTerritory = CStr(vNode)
                    Exit Function
                End If
            Next vSpace
        Next vType
    Next vNode

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsCodeSpacesSheet.CodeSpaceTerritory", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : A territory and the territories containing it, closest first : the node itself,
'                   then its ancestors from the nearest up
'-- Prerequisites : none
'-- Invoked       : Me>CodeSpaceTerritory, >GroupsCodeSpaceCandidates
'-- Args          : sTerritoryNodeID - the node (materialized path) ; "" = none
'-- Returns       : a Collection of node IDs ; empty when there is no node
'----------------------------------------------------------
Private Function TerritoryAndAncestors(ByVal sTerritoryNodeID As String) As Collection

    On Error GoTo ErrH:

Dim cNodes      As Collection, cAncestors As Collection
Dim sNode       As String
Dim i           As Long

    Set cNodes = New Collection
    Set TerritoryAndAncestors = cNodes
    sNode = Trim$(sTerritoryNodeID)
    If Len(sNode) = 0 Then Exit Function

    cNodes.Add sNode
    Set cAncestors = ThisWorkbook.Maps.MapsTaxonomySheet.GetNodeAncestors(sNode)
    For i = cAncestors.Count To 1 Step -1
        cNodes.Add CStr(cAncestors(i))
    Next i

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsCodeSpacesSheet.TerritoryAndAncestors", Err.Description, Erl

End Function



'--------------------------
' Cache
'--------------------------

'----------------------------------------------------------
'-- Purpose       : Drops every cache - use after editing the reference data sheets
'-- Invoked       : Me>LoadReferenceSheets ; xdevProjectObjectsTests>xdevProbeCodeSpaces
'----------------------------------------------------------
Public Sub ClearCache()
    Set cdctSpaces = Nothing
    Set cdctTypes = Nothing
    Set cdctTypeSpaces = Nothing
    Set cdctSpaceTypes = Nothing
    Set cdctTerritoryTypes = Nothing
    Set cdctLabels = Nothing
    csLabelsLang = vbNullString
End Sub

'----------------------------------------------------------
'-- Purpose       : Reads both reference data sheets into the caches, and validates them : a code space
'                   declared once, with sane lengths a SourceID can hold, and a known parent ; a sectors type declared
'                   once, on a taxonomy node, with a numeric order, coded by known spaces cited once
'-- Prerequisites : the reference data sheets are in the reference library
'-- Invoked       : Me>CodeSpaceExists, >GetCodeSpaceLabel, >GetCodeSpaces, >GetSectorsTypeLabel,
'                   >GetSectorsTypes, >GetSectorsTypeUnitLabel, >SpaceKey, >TypeKey, >UnknownCodeSpacesOf
'-- N.B           : the reference data is product data : a fault raises, nothing is skipped. A half-read
'                   reference data would answer "unknown space" for a space it declares
'----------------------------------------------------------
Private Sub LoadReferenceSheets()

    On Error GoTo ErrH:

Dim avRows      As Variant
Dim avRow()     As Variant
Dim cSpaces     As Collection
Dim dctSeen     As gpcDictionary
Dim vKey        As Variant, vSpace As Variant
Dim sKey        As String, sSpace As String, sTerritory As String, sParent As String
Dim i           As Long, j As Long

    ClearCache
    Set cdctSpaces = New gpcDictionary
    Set cdctTypes = New gpcDictionary
    Set cdctTypeSpaces = New gpcDictionary
    Set cdctSpaceTypes = New gpcDictionary
    Set cdctTerritoryTypes = New gpcDictionary

'---- Code spaces
    avRows = fmodRangesFunctions.GetBlockAsArray( _
                Me.CodeSpacesSheet, _
                ceRNG_CDSPDC_ROW_FIRSTDATA, ceRNG_CDSPCS_COL_CODESPACE, _
                0, ceRNG_CDSPCS_COL_REFERENCE)
    
    ReDim avRow(ceRNG_CDSPCS_COL_CODESPACE To ceRNG_CDSPCS_COL_REFERENCE)
    
    For i = LBound(avRows, 1) To UBound(avRows, 1)
        
        For j = LBound(avRow) To UBound(avRow)
            avRow(j) = Trim$(CStr(avRows(i, j) & vbNullString))
        Next j
        sKey = UCase$(avRow(ceRNG_CDSPCS_COL_CODESPACE))
        
        If Len(sKey) = 0 Then RaiseInvalid "a row of Maps_CodeSpaces has no code space"
        
        If cdctSpaces.Exists(sKey) Then RaiseInvalid "code space '" & sKey & "' is declared twice"
        
        If Not (IsNumeric(avRow(ceRNG_CDSPCS_COL_LENGTHMIN)) And IsNumeric(avRow(ceRNG_CDSPCS_COL_LENGTHMAX))) Then _
            RaiseInvalid "code space '" & sKey & "' has no numeric code lengths"
        
        If CLng(avRow(ceRNG_CDSPCS_COL_LENGTHMIN)) < peIDS_SCTSHP_IDLNGTH_SOURCE_MIN Or _
           CLng(avRow(ceRNG_CDSPCS_COL_LENGTHMIN)) > CLng(avRow(ceRNG_CDSPCS_COL_LENGTHMAX)) Then _
            RaiseInvalid "code space '" & sKey & "' has inconsistent code lengths"
        
        '-- the ID model caps a raw code at peIDS_SCTSHP_IDLNGTH_SOURCE_MAX (source controls 3 and 4) : a space allowing
        '   longer codes could never be declared by a source, and offering it would only lead to a refusal
        If CLng(avRow(ceRNG_CDSPCS_COL_LENGTHMAX)) > peIDS_SCTSHP_IDLNGTH_SOURCE_MAX Then _
            RaiseInvalid "code space '" & sKey & "' allows codes of " & avRow(ceRNG_CDSPCS_COL_LENGTHMAX) & _
                " characters, more than the " & peIDS_SCTSHP_IDLNGTH_SOURCE_MAX & " a SourceID holds"
        
        avRow(ceRNG_CDSPCS_COL_CODESPACE) = sKey
        avRow(ceRNG_CDSPCS_COL_PARENT) = UCase$(avRow(ceRNG_CDSPCS_COL_PARENT))
        cdctSpaces.Add sKey, avRow
        cdctSpaceTypes.Add sKey, New Collection
    
    Next i

'---- Parents : checked once every space is known, a parent may sit below its child in the sheet
    For Each vKey In cdctSpaces.Keys
        avRow = cdctSpaces.Item(CStr(vKey))
        sParent = CStr(avRow(ceRNG_CDSPCS_COL_PARENT))
        If Len(sParent) > 0 Then
            If sParent = CStr(vKey) Or Not cdctSpaces.Exists(sParent) Then _
                RaiseInvalid "code space '" & CStr(vKey) & "' nests in an unknown space '" & sParent & "'"
        End If
    Next vKey

'---- sectors types
    avRows = fmodRangesFunctions.GetBlockAsArray( _
                Me.SectorsTypesSheet, _
                ceRNG_CDSPDC_ROW_FIRSTDATA, ceRNG_SCTTYP_COL_KEY, _
                0, ceRNG_SCTTYP_COL_UNITLABEL)
    
    ReDim avRow(ceRNG_SCTTYP_COL_KEY To ceRNG_SCTTYP_COL_UNITLABEL)
    
    For i = LBound(avRows, 1) To UBound(avRows, 1)
        
        For j = LBound(avRow) To UBound(avRow)
            avRow(j) = Trim$(CStr(avRows(i, j) & vbNullString))
        Next j
        sKey = UCase$(avRow(ceRNG_SCTTYP_COL_KEY))
        
        If Len(sKey) = 0 Then RaiseInvalid "a row of Maps_SectorsTypes has no sectors type"
        If cdctTypes.Exists(sKey) Then RaiseInvalid "sectors type '" & sKey & "' is declared twice"
        
        sTerritory = CStr(avRow(ceRNG_SCTTYP_COL_TERRITORY))
        If Len(sTerritory) = 0 Then
            sTerritory = csTERRITORY_WORLD
        ElseIf Not ThisWorkbook.Maps.MapsTaxonomySheet.NodeExists(sTerritory) Then
            RaiseInvalid "sectors type '" & sKey & "' sits on an unknown taxonomy node '" & sTerritory & "'"
        End If
        
        If Not IsNumeric(avRow(ceRNG_SCTTYP_COL_ORDER)) Then _
            RaiseInvalid "sectors type '" & sKey & "' has no numeric order"
        If Len(avRow(ceRNG_SCTTYP_COL_UNITLABEL)) = 0 Then _
            RaiseInvalid "sectors type '" & sKey & "' has no unit label"
            
        avRow(ceRNG_SCTTYP_COL_KEY) = sKey
        avRow(ceRNG_SCTTYP_COL_TERRITORY) = sTerritory

        '-- the spaces coding it, in cell order : each one known, each one cited once
        Set cSpaces = New Collection
        Set dctSeen = New gpcDictionary
        For Each vSpace In Split(CStr(avRow(ceRNG_SCTTYP_COL_CODESPACES)), ThisWorkbook.PROJECTFIELDSPLITTER)
            sSpace = UCase$(Trim$(CStr(vSpace)))
            If Len(sSpace) > 0 Then
                If Not cdctSpaces.Exists(sSpace) Then _
                    RaiseInvalid "sectors type '" & sKey & "' is coded by an unknown space '" & sSpace & "'"
                If dctSeen.Exists(sSpace) Then _
                    RaiseInvalid "sectors type '" & sKey & "' cites '" & sSpace & "' twice"
                dctSeen.Add sSpace, vbNullString
                cSpaces.Add sSpace
                cdctSpaceTypes.Item(sSpace).Add sKey
            End If
        Next vSpace
        If cSpaces.Count = 0 Then RaiseInvalid "sectors type '" & sKey & "' is coded by no space"

        cdctTypes.Add sKey, avRow
        cdctTypeSpaces.Add sKey, cSpaces
        If Not cdctTerritoryTypes.Exists(sTerritory) Then cdctTerritoryTypes.Add sTerritory, New Collection
        InsertByOrder cdctTerritoryTypes.Item(sTerritory), sKey, CLng(avRow(ceRNG_SCTTYP_COL_ORDER))
    Next i

    Exit Sub

ErrH:
    Dim lErrN As Long, sErrSrc As String, sErrDesc As String, lErrLine As Long
    lErrN = Err.Number: sErrSrc = Err.Source: sErrDesc = Err.Description: lErrLine = Erl
    ClearCache
    fmodErrors_RaiseError lErrN, sErrSrc, "mxMapsCodeSpacesSheet.LoadReferenceSheets", sErrDesc, lErrLine

End Sub

'----------------------------------------------------------
'-- Purpose       : The label cache of one language, rebuilt when another language is asked
'-- Prerequisites : the reference data is loaded
'-- Invoked       : Me>GetCodeSpaceLabel, >GetSectorsTypeLabel, >GetSectorsTypeUnitLabel
'-- Args          : sLang - target language ; "" = the UI language
'-- N.B           : the localizer caches one translation sheet at a time. Resolved on demand, these
'                   labels would reload a matrix at every switch with the taxonomy labels of the
'                   same tree : they are resolved all at once, one sheet, one pass
'----------------------------------------------------------
Private Function Labels(ByVal sLang As String) As gpcDictionary

    On Error GoTo ErrH:

Dim avRow() As Variant
Dim vKey    As Variant
Dim oTransWbk As Workbook

    If Len(sLang) = 0 Then sLang = ThisWorkbook.Maps.MapsLocalizer.Language

    If cdctLabels Is Nothing Or sLang <> csLabelsLang Then
        Set cdctLabels = New gpcDictionary
        Set oTransWbk = Me.CodeSpacesSheet.Parent
        With ThisWorkbook.Maps.MapsLocalizer
            For Each vKey In cdctSpaces.Keys
                avRow = cdctSpaces.Item(CStr(vKey))
                cdctLabels.Add csLABELKEY_SPACE & CStr(vKey), CStr(.GetLocalizedMapItemText( _
                    oTransWbk, csCODENAME_SECTORSTYPESTRANSLATION, sLang, CStr(vKey), _
                    peOBJ_MAPSRC_TXTTYPE_CODESPACELABEL, avRow(ceRNG_CDSPCS_COL_LABEL)))
            Next vKey
            For Each vKey In cdctTypes.Keys
                avRow = cdctTypes.Item(CStr(vKey))
                cdctLabels.Add csLABELKEY_TYPE & CStr(vKey), CStr(.GetLocalizedMapItemText( _
                    oTransWbk, csCODENAME_SECTORSTYPESTRANSLATION, sLang, CStr(vKey), _
                    peOBJ_MAPSRC_TXTTYPE_SECTORSTYPELABEL, avRow(ceRNG_SCTTYP_COL_LABEL)))
                cdctLabels.Add csLABELKEY_UNIT & CStr(vKey), CStr(.GetLocalizedMapItemText( _
                    oTransWbk, csCODENAME_SECTORSTYPESTRANSLATION, sLang, CStr(vKey), _
                    peOBJ_MAPSRC_TXTTYPE_SECTORSTYPEUNITLABEL, avRow(ceRNG_SCTTYP_COL_UNITLABEL)))
            Next vKey
        End With
        csLabelsLang = sLang
    End If

    Set Labels = cdctLabels

    Exit Function

ErrH:
    Dim lErrN As Long, sErrSrc As String, sErrDesc As String, lErrLine As Long
    lErrN = Err.Number: sErrSrc = Err.Source: sErrDesc = Err.Description: lErrLine = Erl
    Set cdctLabels = Nothing
    fmodErrors_RaiseError lErrN, sErrSrc, "mxMapsCodeSpacesSheet.Labels", sErrDesc, lErrLine

End Function

'----------------------------------------------------------
'-- Purpose       : Inserts a sectors type into its territory's list at its display rank ; equal
'                   orders keep the sheet order
'-- Prerequisites : every key already in cTypes is in cdctTypes
'-- Invoked       : Me>LoadReferenceSheets
'----------------------------------------------------------
Private Sub InsertByOrder(ByVal cTypes As Collection, ByVal sSectorsType As String, ByVal lOrder As Long)

    On Error GoTo ErrH:

Dim avRow() As Variant
Dim i       As Long

    For i = 1 To cTypes.Count
        avRow = cdctTypes.Item(CStr(cTypes.Item(i)))
        If lOrder < CLng(avRow(ceRNG_SCTTYP_COL_ORDER)) Then
            cTypes.Add sSectorsType, Before:=i
            Exit Sub
        End If
    Next i
    cTypes.Add sSectorsType

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsCodeSpacesSheet.InsertByOrder", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : A copy of a cached Collection : callers may edit what they receive
'-- Invoked       : Me>GetCodeSpaceSectorsTypes, >GetSectorsTypeCodeSpaces, >GetSectorsTypes
'----------------------------------------------------------
Private Function CopyOf(ByVal cSource As Collection) As Collection

Dim vItem As Variant

    Set CopyOf = New Collection
    For Each vItem In cSource
        CopyOf.Add vItem
    Next vItem

End Function

'----------------------------------------------------------
'-- Purpose       : The normalized key of a code space the reference data must declare
'-- Prerequisites : none - loads the reference data if needed
'-- Invoked       : Me>GetCodeLengthMax, >GetCodeLengthMin, >GetCodeSpaceSectorsTypes, >GetParentCodeSpace
'-- Returns       : the upper-case token ; raises peERR_ERRHDL_CODENBR_CODESPACEENTRYUNKNOWN when unknown
'----------------------------------------------------------
Private Function SpaceKey(ByVal sCodeSpace As String) As String

    On Error GoTo ErrH:

Dim sKey As String

    If cdctSpaces Is Nothing Then LoadReferenceSheets
    sKey = UCase$(Trim$(sCodeSpace))
    If Not cdctSpaces.Exists(sKey) Then _
        Err.Raise peERR_ERRHDL_CODENBR_CODESPACEENTRYUNKNOWN, "mxMapsCodeSpacesSheet.SpaceKey", _
            "Code space '" & sKey & "' is not in the code-spaces reference data."
    SpaceKey = sKey

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsCodeSpacesSheet.SpaceKey", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : The normalized key of a sectors type the reference data must declare
'-- Prerequisites : none - loads the reference data if needed
'-- Invoked       : Me>GetSectorsTypeCodeSpaces, >GetSectorsTypeTerritory
'-- Returns       : the upper-case key ; raises peERR_ERRHDL_CODENBR_CODESPACEENTRYUNKNOWN when unknown
'----------------------------------------------------------
Private Function TypeKey(ByVal sSectorsType As String) As String

    On Error GoTo ErrH:

Dim sKey As String

    If cdctSpaces Is Nothing Then LoadReferenceSheets
    sKey = UCase$(Trim$(sSectorsType))
    If Not cdctTypes.Exists(sKey) Then _
        Err.Raise peERR_ERRHDL_CODENBR_CODESPACEENTRYUNKNOWN, "mxMapsCodeSpacesSheet.TypeKey", _
            "sectors type '" & sKey & "' is not in the code-spaces reference data."
    TypeKey = sKey

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsCodeSpacesSheet.TypeKey", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Raises the reference data data fault, naming what is wrong
'-- Invoked       : Me>LoadReferenceSheets
'-- Args          : sWhat - the fault, in words
'----------------------------------------------------------
Private Sub RaiseInvalid(ByVal sWhat As String)
    Err.Raise peERR_ERRHDL_CODENBR_REFERENCEDATAINVALID, "mxMapsCodeSpacesSheet.LoadReferenceSheets", _
        "Code-spaces reference data : " & sWhat & "."
End Sub
