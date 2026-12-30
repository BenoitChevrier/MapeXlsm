VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "mxMapLabels"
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
' Class name    : mxMapLabels
' Hierarchy     : ThisWorkbook > mxMaps > mxMap > mxMapLabels
' Purpose       : The map's label table : every text a drawn map displays, in every language the
'                 map can be drawn in - one row per sector, group and level, one column per
'                 language. Resolved once, at draw time, written into the map's backup sheet, and
'                 read from there afterwards
' Depends on    : mxMap, mxMapSourceSheet, mxMapIDsHandler, mxMapBackupSheet, mxSector,
'                 mxSectorsGroup, mxMapsLocalizer, gpcDictionary, gpcTable
'
' N.B:
' Why all the   :   a drawn map carrying only its current language still needs its library to
'   languages       change language. Carrying them all makes it autonomous for good : opened on a
'                   machine with no library at all, it displays and it switches language. That is
'                   the point of the table, and the reason it is worth its rows
' The shape     :   the shape of a translation matrix, which this project already knows :
'                     row key   <kind>|<key>|<form>   kind S sector, G group, L level
'                                                     form L long, S short (a level has L only)
'                     columns   the source language first, then one per language
'                   A language column is written only when its text differs from the native, so a
'                   map whose code space holds no translation writes two columns, not nineteen.
'                   Reading falls back to the native column, which is exactly what the resolution rules do
' Build order   :   the language is the outer loop, the items the inner one. The localizer holds
'                   one matrix at a time : resolving item by item across languages would reload a
'                   whole matrix per lookup, where this order costs about three per language
' Tolerant      :   a key the table lacks is not a fault - a sector added after the build, a
'                   language added after the draw. The callers ask Has... first and resolve live
'                   otherwise, which needs the library back
'
'------------------------------------------------------------------------------


'--------------------------------------
' Properties
'--------------------------------------
' Parent                                mxMap                               Read-Write  : write-once
' Levels                                gpcDictionary                       Read-Only   : level -> its title in the map'S language (what MapLevels serves)
' Languages                             Variant                             Read-Only   : the language codes the table holds, native first
' RowsCount                             Long                                Read-Only   : texts held, 0 before a build
'--------------------------------------

'--------------------------------------
' Methods
'--------------------------------------
' Public  Build                         ()                                              : resolves every label of the map, in every available language
' Public  RefreshGroups                 ()                                              : resolves the groups' rows again, after a groups modification
' Public  Clear                         ()                                              : empties the table (a rebuild starts here)
' Public  Save                          ()                                              : writes the table into the map's backup sheet
' Public  Load                          ()                                              : reads it back - a drawn map then needs no library
' Public  HasSector                     (ByVal sParentedID As String) As Boolean        : True when the table answers for that sector
' Public  SectorLabel                   (ByVal sParentedID As String, _
'                                        [ByVal eLblSetting As peFCT_UFFRMT_LBLSETGS]) _
'                                                                            As String  : its label in the map's language ; "" when absent
' Public  HasGroup                      (ByVal sGroupID As String) As Boolean           : True when the table answers for that group
' Public  GroupLabel                    (ByVal sGroupID As String, _
'                                        [ByVal eLblSetting As peFCT_UFFRMT_LBLSETGS]) _
'                                                                            As String  : its label in the map's language ; "" when absent
' Public  HasLevel                      (ByVal vLevel As Variant) As Boolean            : True when the table holds that level's title
' Public  LevelTitle                    (ByVal vLevel As Variant) As String             : the level's title in the map's language ; "" when absent
' Private ResolveInto                   (ByVal sColumn As String, ByVal sLang As String, _
'                                        ByVal bAgainstNative As Boolean)               : one pass : every label in one language, into one column
' Private ResolveGroupLevelInto         (ByVal sColumn As String, ByVal sLang As String, _
'                                        ByVal bAgainstNative As Boolean)               : the group level's title, in one language, into one column
' Private ResolveGroupsInto             (ByVal sColumn As String, ByVal sLang As String, _
'                                        ByVal bAgainstNative As Boolean)               : every group's labels, in one language, into one column
' Private KeepText                      (ByVal sRowKey As String, ByVal sColumn As String, _
'                                        ByVal sText As String, _
'                                        ByVal bAgainstNative As Boolean)               : stores a text unless the native already says it
' Private RowKey                        (ByVal sKind As String, ByVal vKey As Variant, _
'                                        ByVal sForm As String) As String               : <kind>|<key>|<form>
' Private FormOf                        (ByVal eLblSetting As peFCT_UFFRMT_LBLSETGS) _
'                                                                            As String  : the form letter of a label setting
' Private StoreText                     (ByVal sRowKey As String, ByVal sLang As String, _
'                                        ByVal sText As String)                         : one cell of the table
' Private TextOf                        (ByVal sRowKey As String, _
'                                        ByVal sLang As String) As String               : a text in one language, falling back to the native
' Private NativeOf                      (ByVal sRowKey As String) As String             : the native column of a row
' Private CurrentLanguage               () As String                                    : the map's language, the interface's when it has none
'--------------------------------------

Option Explicit

'----- Class instance
Private cpParent                        As mxMap
Private cpParentMap                     As mxMap
Private cdctTexts                       As gpcDictionary    'row key -> gpcDictionary (language -> text)
Private cdctLevelsView                  As gpcDictionary    'level -> title, rebuilt when the map's language changes
Private csLevelsViewLang                As String           'the language cdctLevelsView was built in
Private cavLanguages                    As Variant          'the language codes of the table, native first

'----- Class variables
Private coBackupTable                   As gpcTable    'the backup table read at load, rewritten at every save (gpcTable>ToSheet clears its previous block)

'----- Class constants
'-- the three families share one key space : the kind and the form frame the key
Private Const csKEY_SECTOR              As String = "S"
Private Const csKEY_GROUP               As String = "G"
Private Const csKEY_LEVEL               As String = "L"
Private Const csFORM_LONG               As String = "L"
Private Const csFORM_SHORT              As String = "S"


'----------------------------------------------------------
' Properties
'----------------------------------------------------------

''''''''''''''
' Parent
''''''''''''''
Public Property Set Parent(ByVal mxMp As mxMap)
    If (cpParent Is Nothing) Or (mxMp Is Nothing) Then Set cpParent = mxMp
End Property

Public Property Get Parent() As mxMap
    Set Parent = cpParent
End Property

''''''''''''''
' ParentMap
''''''''''''''
Public Property Set ParentMap(ByVal mxPrtMp As mxMap)
    If (cpParentMap Is Nothing) Or (mxPrtMp Is Nothing) Then Set cpParentMap = mxPrtMp
End Property

Public Property Get ParentMap() As mxMap
    Set ParentMap = cpParentMap
End Property

''''''''''''''
' Levels
''''''''''''''
'-- the dictionary mxMap>MapLevels serves : level -> its title. Seven modules read it through that
'   property, none of them knows this class. Rebuilt when the map's language changes, because the
'   table holds every language and this view holds one
Public Property Get Levels() As gpcDictionary

    On Error GoTo ErrH:

Dim vKey    As Variant
Dim sKey    As String
Dim sPrefix As String

    If cdctLevelsView Is Nothing Or StrComp(csLevelsViewLang, CurrentLanguage, vbBinaryCompare) <> 0 Then
        Set cdctLevelsView = New gpcDictionary
        csLevelsViewLang = CurrentLanguage
        sPrefix = csKEY_LEVEL & ThisWorkbook.PROJECTFIELDSPLITTER
        If Not cdctTexts Is Nothing Then
            For Each vKey In cdctTexts.Keys
                sKey = CStr(vKey)
                If Left$(sKey, Len(sPrefix)) = sPrefix Then
                    cdctLevelsView(Split(sKey, ThisWorkbook.PROJECTFIELDSPLITTER)(1)) = _
                        TextOf(sKey, csLevelsViewLang)
                End If
            Next vKey
        End If
    End If
    Set Levels = cdctLevelsView

    Exit Property

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapLabels.Levels", Err.Description, Erl

End Property

''''''''''''''
' Languages
''''''''''''''
Public Property Get Languages() As Variant
    Languages = cavLanguages
End Property

''''''''''''''
' RowsCount
''''''''''''''
Public Property Get RowsCount() As Long
    If Not cdctTexts Is Nothing Then RowsCount = cdctTexts.Count
End Property


'----------------------------------------------------------
' Methods
'----------------------------------------------------------

'----------------------------------------------------------
'-- Purpose       : Resolves every label the map displays, in every language the source offers
'-- Prerequisites : Me>Parent, its Sectors and its SectorsGroups are loaded
'-- Invoked       : mxMap>DrawMap, >RelabelMap
'-- Args          : none
'-- N.B           : the order matters twice. The language is the outer loop, so that the source's matrix
'                   is read once per language and not once per lookup. Inside a language the levels come
'                   first : the labels of the sectors types live in another matrix, and resolving them
'                   first leaves the source's own loaded
'-- N.B           : this table only remembers what the resolvers answered : mxMapSourceSheet>GetLevelTitle
'                   for the levels, >GetSectorLabel for the sectors, mxSectorsGroup>ResolveLabel for the
'                   groups. A language is written only where it differs from the native
'----------------------------------------------------------
Public Sub Build()

    On Error GoTo ErrH:

Dim vLang    As Variant
Dim sLang    As String, sSrcLang As String

    Clear
    If Me.Parent Is Nothing Then Exit Sub
    If Me.Parent.MapSourceSheet Is Nothing Then Exit Sub

'---- the languages this source offers : its own, its matrix columns, its code lists columns
    cavLanguages = ThisWorkbook.Maps.MapsLocalizer.GetSourceAvailableLanguages( _
                       Me.Parent.MapSourceSheet, Me.Parent.DefaultLanguage)
    If Not IsArray(cavLanguages) Then Exit Sub

'---- the source language column first : every other one is written against it
    sSrcLang = Me.Parent.MapSourceSheet.GetSettingsMapLanguage
    If Len(sSrcLang) = 0 Then sSrcLang = CStr(cavLanguages(LBound(cavLanguages)))
    ResolveInto ThisWorkbook.Maps.MapsLocalizer.SourceLanguageCode, sSrcLang, False

'---- one pass per language, the native one excepted : it is the column just written
    For Each vLang In cavLanguages
        sLang = CStr(vLang)
        If Len(sLang) > 0 And StrComp(sLang, sSrcLang, vbTextCompare) <> 0 Then
            ResolveInto sLang, sLang, True
        End If
    Next vLang

    Set cdctLevelsView = Nothing

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapLabels.Build", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Resolves the groups' rows again - their labels and the title of their level - in
'                   every language of the table, after the groups changed
'-- Prerequisites : Me>Parent and its SectorsGroups hold the new groups
'-- Invoked       : mxSectorsGroups>FinishGroupsModification
'-- Args          : none
'-- N.B           : a groups modification keeps the sectors : only the groups' rows go. A group ID is
'                   reused from one modification to the next (G01, G02...), so a row left behind would
'                   answer with the previous group's label
'-- N.B           : the table is rebuilt, the group rows first : the level titles are read in its order
'                   (Me>Levels), and the group level is the first one
'-- N.B           : no library is needed : the groups are user-typed, and the level title is an interface
'                   text. The native language is the map's (mxMap>DefaultLanguage). A map without a label
'                   table resolves every label live : there is nothing to refresh
'----------------------------------------------------------
Public Sub RefreshGroups()

    On Error GoTo ErrH:

Dim dctFormer       As gpcDictionary
Dim vKey            As Variant, vLang As Variant
Dim sKey            As String, sLang As String
Dim sSrcLang        As String, sSrcCode As String
Dim sGroupPrefix    As String, sGroupLevelKey As String

    If Me.RowsCount = 0 Then Exit Sub

    sSrcLang = Me.Parent.DefaultLanguage
    If Len(sSrcLang) = 0 Then _
        Err.Raise peERR_ERRHDL_CODENBR_UNEXPECTEDACTION, "mxMapLabels.RefreshGroups", _
                  "The map has no native language : its groups' labels cannot be written"
    sSrcCode = ThisWorkbook.Maps.MapsLocalizer.SourceLanguageCode
    sGroupPrefix = csKEY_GROUP & ThisWorkbook.PROJECTFIELDSPLITTER
    sGroupLevelKey = RowKey(csKEY_LEVEL, Me.Parent.MapIDsHandler.SetIDLevelID(peLevel0), csFORM_LONG)

'---- the group rows first, in a new table : the native column, then one pass per language
    Set dctFormer = cdctTexts
    Set cdctTexts = New gpcDictionary
    ResolveGroupLevelInto sSrcCode, sSrcLang, False
    ResolveGroupsInto sSrcCode, sSrcLang, False
    If IsArray(cavLanguages) Then
        For Each vLang In cavLanguages
            sLang = CStr(vLang)
            If Len(sLang) > 0 _
               And StrComp(sLang, sSrcLang, vbTextCompare) <> 0 _
               And StrComp(sLang, sSrcCode, vbTextCompare) <> 0 Then
                ResolveGroupLevelInto sLang, sLang, True
                ResolveGroupsInto sLang, sLang, True
            End If
        Next vLang
    End If

'---- then every other row, in the same order : the previous group rows stay behind
    For Each vKey In dctFormer.Keys
        sKey = CStr(vKey)
        If Left$(sKey, Len(sGroupPrefix)) <> sGroupPrefix And sKey <> sGroupLevelKey Then
            cdctTexts.Add sKey, dctFormer.Item(sKey)
        End If
    Next vKey

    Set cdctLevelsView = Nothing

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapLabels.RefreshGroups", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : One pass of Build : resolves every label in one language, into one column
'-- Prerequisites : Me>Parent is set
'-- Invoked       : Me>Build
'-- Args          : sColumn        - the column the texts go to (the reserved source code, or an LCID)
'                   sLang          - the language to resolve in
'                   bAgainstNative - True to store only what the native column does not already say
'-- N.B           : levels first, sectors then, groups last (see Build). A level is resolved once per
'                   pass, and so is the matrix codename handed to every sector : resolving it walks every
'                   sheet of the library
'-- N.B           : the group level and the groups are resolved by their own procedures, which
'                   Me>RefreshGroups calls too
'----------------------------------------------------------
Private Sub ResolveInto(ByVal sColumn As String, ByVal sLang As String, ByVal bAgainstNative As Boolean)

    On Error GoTo ErrH:

Dim dctLevelsDone   As gpcDictionary
Dim mxSct           As mxSector
Dim sTransCodeName  As String

    Set dctLevelsDone = New gpcDictionary

'---- the group level, first of the levels
    ResolveGroupLevelInto sColumn, sLang, bAgainstNative

    With Me.Parent

'---- the levels
        If Not .Sectors Is Nothing Then
            For Each mxSct In .Sectors
                If Not dctLevelsDone.Exists(mxSct.Level) Then
                    dctLevelsDone.Add mxSct.Level, True
                    KeepText RowKey(csKEY_LEVEL, mxSct.Level, csFORM_LONG), sColumn, _
                        .MapSourceSheet.GetLevelTitle(CInt(mxSct.Level), mxSct.LevelLabel, sLang), _
                        bAgainstNative
                End If
            Next mxSct

'---- the sectors, the matrix codename resolved once for the whole pass
            sTransCodeName = .MapSourceSheet.MapTranslationSheetCodeName
            For Each mxSct In .Sectors
                KeepText RowKey(csKEY_SECTOR, mxSct.ParentedID, csFORM_LONG), sColumn, _
                    .MapSourceSheet.GetSectorLabel(mxSct.ParentedID, mxSct.SourceID, _
                        CInt(mxSct.Level), mxSct.LongLabel, peOBJ_MAPSRC_TXTTYPE_LONGLABEL, sLang, sTransCodeName), _
                    bAgainstNative
                KeepText RowKey(csKEY_SECTOR, mxSct.ParentedID, csFORM_SHORT), sColumn, _
                    .MapSourceSheet.GetSectorLabel(mxSct.ParentedID, mxSct.SourceID, _
                        CInt(mxSct.Level), mxSct.ShortLabel, peOBJ_MAPSRC_TXTTYPE_SHORTLABEL, sLang, sTransCodeName), _
                    bAgainstNative
            Next mxSct
        End If

    End With

'---- the groups
    ResolveGroupsInto sColumn, sLang, bAgainstNative

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapLabels.ResolveInto", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : The title of the group level (level 0), in one language, into one column
'-- Prerequisites : Me>Parent is set
'-- Invoked       : Me>ResolveInto, >RefreshGroups
'-- Args          : sColumn        - the column the text goes to
'                   sLang          - the language to resolve in
'                   bAgainstNative - True to store it only where the native column says otherwise
'-- N.B           : an interface text : no library is needed
'----------------------------------------------------------
Private Sub ResolveGroupLevelInto(ByVal sColumn As String, ByVal sLang As String, ByVal bAgainstNative As Boolean)

    On Error GoTo ErrH:

    With Me.Parent
        If .AreGroupsDefined Then
            KeepText RowKey(csKEY_LEVEL, .MapIDsHandler.SetIDLevelID(peLevel0), csFORM_LONG), _
                sColumn, ThisWorkbook.Maps.MapsLocalizer.GetText("PJT_SECTGRPS_OBJ_LBEL_GROUP", sLang), _
                bAgainstNative
        End If
    End With

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapLabels.ResolveGroupLevelInto", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Every group's labels, long and short, in one language, into one column
'-- Prerequisites : Me>Parent is set
'-- Invoked       : Me>ResolveInto, >RefreshGroups
'-- Args          : sColumn        - the column the texts go to
'                   sLang          - the language to resolve in
'                   bAgainstNative - True to store only what the native column does not already say
'-- N.B           : the groups are visited in the order of their translation sheet : the localizer holds
'                   one matrix, so each sheet is read once per language
'----------------------------------------------------------
Private Sub ResolveGroupsInto(ByVal sColumn As String, ByVal sLang As String, ByVal bAgainstNative As Boolean)

    On Error GoTo ErrH:

Dim mxSctGrp        As mxSectorsGroup
Dim mxSctGrp2       As mxSectorsGroup
Dim dctSheetsDone   As gpcDictionary

    With Me.Parent
        If Not .SectorsGroups Is Nothing Then
            Set dctSheetsDone = New gpcDictionary
            For Each mxSctGrp In .SectorsGroups
                If Not dctSheetsDone.Exists(mxSctGrp.TranslationSheetCodeName) Then
                    dctSheetsDone.Add mxSctGrp.TranslationSheetCodeName, True
                    For Each mxSctGrp2 In .SectorsGroups
                        If mxSctGrp2.TranslationSheetCodeName = mxSctGrp.TranslationSheetCodeName Then
                            KeepText RowKey(csKEY_GROUP, mxSctGrp2.GroupID, csFORM_LONG), sColumn, _
                                mxSctGrp2.ResolveLabel(peFCT_UFFRMT_LBLSETG_LONGLBL, sLang), bAgainstNative
                            KeepText RowKey(csKEY_GROUP, mxSctGrp2.GroupID, csFORM_SHORT), sColumn, _
                                mxSctGrp2.ResolveLabel(peFCT_UFFRMT_LBLSETG_SHORTLBL, sLang), bAgainstNative
                        End If
                    Next mxSctGrp2
                End If
            Next mxSctGrp
        End If
    End With

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapLabels.ResolveGroupsInto", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Stores one text, unless the native column already says exactly that
'-- Prerequisites : none
'-- Invoked       : Me>ResolveInto, >ResolveGroupLevelInto, >ResolveGroupsInto
'-- Args          : sRowKey        - the row
'                   sColumn        - the column
'                   sText          - the resolved text
'                   bAgainstNative - False on the native pass, which stores unconditionally
'----------------------------------------------------------
Private Sub KeepText(ByVal sRowKey As String, ByVal sColumn As String, _
                     ByVal sText As String, ByVal bAgainstNative As Boolean)

    On Error GoTo ErrH:

    If bAgainstNative Then
        If StrComp(sText, NativeOf(sRowKey), vbBinaryCompare) = 0 Then Exit Sub
    End If
    StoreText sRowKey, sColumn, sText

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapLabels.KeepText", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Empties the table - a rebuild starts here, and so does a map being torn down
'-- Prerequisites : none
'-- Invoked       : Me>Build, >Load ; mxMap (initialization)
'-- Args          : none
'----------------------------------------------------------
Public Sub Clear()

    On Error GoTo ErrH:

    Set cdctTexts = New gpcDictionary
    Set cdctLevelsView = Nothing
    csLevelsViewLang = vbNullString
    cavLanguages = Empty

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapLabels.Clear", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Writes the table into the map's backup sheet
'-- Prerequisites : Me>Parent and its MapBackupSheet resolve ; the table is built
'-- Invoked       : mxMap>DrawMap, >RelabelMap ; mxSectorsGroups>FinishGroupsModification
'-- Args          : none
'-- N.B           : the columns are the languages the source offers, native first. gpcTable is rectangular
'                   by contract, so a language that says nothing new writes an empty cell, read as the
'                   native
'-- N.B           : the cells are laid in one array, then loaded in bulk (gpcTable>FromArrays), which is
'                   far faster than cell by cell. A row is visited by its texts, one or two, not by the
'                   columns
'----------------------------------------------------------
Public Sub Save()

    On Error GoTo ErrH:

Dim dctCols         As gpcDictionary            'column code -> its index in the arrays
Dim dctRow          As gpcDictionary
Dim avRowKeys()     As Variant
Dim avColumnKeys()  As Variant
Dim avValues()      As Variant
Dim vRow            As Variant, vCol As Variant, vLang As Variant
Dim sSrcCode        As String
Dim lRow            As Long, lCol As Long

    If Me.Parent Is Nothing Or cdctTexts Is Nothing Then Exit Sub
    If cdctTexts.Count = 0 Then Exit Sub

    sSrcCode = ThisWorkbook.Maps.MapsLocalizer.SourceLanguageCode

'---- the columns, native first, then in the order the source offers them
    Set dctCols = New gpcDictionary
    dctCols.Add sSrcCode, 1
    If IsArray(cavLanguages) Then
        For Each vLang In cavLanguages
            If Len(CStr(vLang)) > 0 Then
                If Not dctCols.Exists(CStr(vLang)) Then dctCols.Add CStr(vLang), dctCols.Count + 1
            End If
        Next vLang
    End If
    ReDim avColumnKeys(1 To 1, 1 To dctCols.Count)
    For Each vCol In dctCols.Keys
        avColumnKeys(1, dctCols.Item(vCol)) = CStr(vCol)
    Next vCol

'---- the cells : empty strings, then each row's texts in their columns
    ReDim avRowKeys(1 To cdctTexts.Count, 1 To 1)
    ReDim avValues(1 To cdctTexts.Count, 1 To dctCols.Count)
    For lRow = 1 To cdctTexts.Count
        For lCol = 1 To dctCols.Count
            avValues(lRow, lCol) = vbNullString
        Next lCol
    Next lRow
    lRow = 0
    For Each vRow In cdctTexts.Keys
        lRow = lRow + 1
        avRowKeys(lRow, 1) = CStr(vRow)
        Set dctRow = cdctTexts.Item(CStr(vRow))
        For Each vCol In dctRow.Keys
            If Not dctCols.Exists(CStr(vCol)) Then _
                Err.Raise peERR_ERRHDL_CODENBR_UNEXPECTEDACTION, "mxMapLabels.Save", _
                          "Row '" & vRow & "' holds a text in '" & vCol & "', a language the table has no column for"
            avValues(lRow, dctCols.Item(CStr(vCol))) = dctRow.Item(CStr(vCol))
        Next vCol
    Next vRow

    '-- The table read at load is the one rewritten : it knows the block it read, which gpcTable>ToSheet
    '   clears before writing. A new table would leave the last rows of a longer block on the sheet
    If coBackupTable Is Nothing Then Set coBackupTable = New gpcTable Else coBackupTable.Clear
    coBackupTable.FromArrays avRowKeys, avColumnKeys, avValues

    Me.Parent.MapBackupSheet.SaveTableLabels coBackupTable

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapLabels.Save", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Reads the table back from the map's backup sheet
'-- Prerequisites : Me>Parent and its MapBackupSheet resolve
'-- Invoked       : mxMaps>LoadMap
'-- Args          : none
'-- N.B           : no defensive rebuild here - the project rule. A map that carries no labels
'                   block leaves the table empty, and every getter answers Has...=False, so the
'                   callers resolve live : that one needs the library back
'-- N.B           : the columns are read from the sheet, never assumed : a map drawn when its
'                   source offered twelve languages carries twelve, and says so
'----------------------------------------------------------
Public Sub Load()

    On Error GoTo ErrH:

Dim gpcTbl  As gpcTable
Dim avCols  As Variant
Dim vRow    As Variant
Dim sText   As String
Dim i       As Long

    Clear
    If Me.Parent Is Nothing Then Exit Sub

    Set gpcTbl = Me.Parent.MapBackupSheet.LoadTableLabels
    Set coBackupTable = gpcTbl          'kept : the next save rewrites this very table, and so clears its block
    If gpcTbl Is Nothing Then Exit Sub
    If gpcTbl.Count = 0 Then Exit Sub

    avCols = gpcTbl.ListsKeys       'every column key at once : ListsKeys(i) is 1-BASED
    cavLanguages = avCols

    For Each vRow In gpcTbl.RowsHeaders.Keys
        For i = LBound(avCols) To UBound(avCols)
            sText = CStr(gpcTbl(CStr(avCols(i)), CStr(vRow)) & vbNullString)
            If Len(sText) > 0 Then StoreText CStr(vRow), CStr(avCols(i)), sText
        Next i
    Next vRow

    Set cdctLevelsView = Nothing

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapLabels.Load", Err.Description, Erl

End Sub


'----------------------------------------------------------
'-- Purpose       : True when the table answers for that sector
'-- Prerequisites : none
'-- Invoked       : mxSector>GetLabel
'-- Args          : sParentedID - the sector's ParentedID
'----------------------------------------------------------
Public Function HasSector(ByVal sParentedID As String) As Boolean

    On Error GoTo ErrH:

    If cdctTexts Is Nothing Then Exit Function
    HasSector = cdctTexts.Exists(RowKey(csKEY_SECTOR, sParentedID, csFORM_LONG))

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapLabels.HasSector", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : A sector's label, long or short, in the map's language
'-- Prerequisites : none (tolerant : "" when the table does not hold that sector)
'-- Invoked       : mxSector>GetLabel
'-- Args          : sParentedID  - the sector's ParentedID
'                   eLblSetting  - the label form, the long label by default
'-- N.B           : an empty answer is legitimate - a sector may genuinely have no short label.
'                   HasSector is what tells absence from emptiness
'----------------------------------------------------------
Public Function SectorLabel( _
    ByVal sParentedID As String, _
    Optional ByVal eLblSetting As peFCT_UFFRMT_LBLSETGS = peFCT_UFFRMT_LBLSETG_LONGLBL) As String

    On Error GoTo ErrH:

    SectorLabel = TextOf(RowKey(csKEY_SECTOR, sParentedID, FormOf(eLblSetting)), CurrentLanguage)

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapLabels.SectorLabel", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : True when the table answers for that group
'-- Prerequisites : none
'-- Invoked       : mxSectorsGroup>GetLabel
'-- Args          : sGroupID - the group's ID
'----------------------------------------------------------
Public Function HasGroup(ByVal sGroupID As String) As Boolean

    On Error GoTo ErrH:

    If cdctTexts Is Nothing Then Exit Function
    HasGroup = cdctTexts.Exists(RowKey(csKEY_GROUP, sGroupID, csFORM_LONG))

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapLabels.HasGroup", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : A group's label, long or short, in the map's language
'-- Prerequisites : none (tolerant : "" when the table does not hold that group)
'-- Invoked       : mxSectorsGroup>GetLabel
'-- Args          : sGroupID    - the group's ID
'                   eLblSetting - the label form, the long label by default
'----------------------------------------------------------
Public Function GroupLabel( _
    ByVal sGroupID As String, _
    Optional ByVal eLblSetting As peFCT_UFFRMT_LBLSETGS = peFCT_UFFRMT_LBLSETG_LONGLBL) As String

    On Error GoTo ErrH:

    GroupLabel = TextOf(RowKey(csKEY_GROUP, sGroupID, FormOf(eLblSetting)), CurrentLanguage)

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapLabels.GroupLabel", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : True when the table holds that level's title
'-- Prerequisites : none
'-- Invoked       : -
'-- Args          : vLevel - the level, as the sectors write it
'----------------------------------------------------------
Public Function HasLevel(ByVal vLevel As Variant) As Boolean

    On Error GoTo ErrH:

    If cdctTexts Is Nothing Then Exit Function
    HasLevel = cdctTexts.Exists(RowKey(csKEY_LEVEL, vLevel, csFORM_LONG))

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapLabels.HasLevel", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : A level's title, in the map's language
'-- Prerequisites : none (tolerant : "" when the table does not hold that level)
'-- Invoked       : -
'-- Args          : vLevel - the level, as the sectors write it
'----------------------------------------------------------
Public Function LevelTitle(ByVal vLevel As Variant) As String

    On Error GoTo ErrH:

    LevelTitle = TextOf(RowKey(csKEY_LEVEL, vLevel, csFORM_LONG), CurrentLanguage)

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapLabels.LevelTitle", Err.Description, Erl

End Function


'--------------------------
' Keys, storage and reading
'--------------------------

'----------------------------------------------------------
'-- Purpose       : The row key of one text : <kind>|<key>|<form>
'-- Invoked       : Me (7 procedures)
'-- N.B           : the field splitter is safe as a separator - a ParentedID and a GroupID are
'                   built with the string splitter ("_"), never with this one
'----------------------------------------------------------
Private Function RowKey(ByVal sKind As String, ByVal vKey As Variant, ByVal sForm As String) As String
    RowKey = sKind & ThisWorkbook.PROJECTFIELDSPLITTER & CStr(vKey) & _
             ThisWorkbook.PROJECTFIELDSPLITTER & sForm
End Function

'----------------------------------------------------------
'-- Purpose       : The form letter of a label setting
'-- Invoked       : Me>GroupLabel, >SectorLabel
'----------------------------------------------------------
Private Function FormOf(ByVal eLblSetting As peFCT_UFFRMT_LBLSETGS) As String
    If eLblSetting = peFCT_UFFRMT_LBLSETG_SHORTLBL Then FormOf = csFORM_SHORT Else FormOf = csFORM_LONG
End Function

'----------------------------------------------------------
'-- Purpose       : Stores one text in one language
'-- Invoked       : Me>KeepText, >Load
'----------------------------------------------------------
Private Sub StoreText(ByVal sRowKey As String, ByVal sLang As String, ByVal sText As String)

    On Error GoTo ErrH:

Dim dctRow As gpcDictionary

    If cdctTexts Is Nothing Then Set cdctTexts = New gpcDictionary
    If cdctTexts.Exists(sRowKey) Then
        Set dctRow = cdctTexts.Item(sRowKey)
    Else
        Set dctRow = New gpcDictionary
        cdctTexts.Add sRowKey, dctRow
    End If
    dctRow(sLang) = sText

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapLabels.StoreText", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : A text in one language, falling back to the native column
'-- Prerequisites : none (tolerant : "" when the row is absent)
'-- Invoked       : Me (5 procedures)
'-- N.B           : the fallback is the rule the resolution follows : a language column exists
'                   only where it says something the native does not
'----------------------------------------------------------
Private Function TextOf(ByVal sRowKey As String, ByVal sLang As String) As String

    On Error GoTo ErrH:

Dim dctRow As gpcDictionary

    If cdctTexts Is Nothing Then Exit Function
    If Not cdctTexts.Exists(sRowKey) Then Exit Function
    Set dctRow = cdctTexts.Item(sRowKey)
    If dctRow.Exists(sLang) Then
        TextOf = CStr(dctRow.Item(sLang))
    Else
        TextOf = NativeOf(sRowKey)
    End If

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapLabels.TextOf", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : The native column of a row
'-- Prerequisites : none (tolerant : "" when the row is absent)
'-- Invoked       : Me>KeepText, >TextOf
'----------------------------------------------------------
Private Function NativeOf(ByVal sRowKey As String) As String

    On Error GoTo ErrH:

Dim dctRow  As gpcDictionary
Dim sSrc    As String

    If cdctTexts Is Nothing Then Exit Function
    If Not cdctTexts.Exists(sRowKey) Then Exit Function
    Set dctRow = cdctTexts.Item(sRowKey)
    sSrc = ThisWorkbook.Maps.MapsLocalizer.SourceLanguageCode
    If dctRow.Exists(sSrc) Then NativeOf = CStr(dctRow.Item(sSrc))

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapLabels.NativeOf", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : The language the table is read in : the map's, the interface's when it has none
'-- Invoked       : Me (4 procedures)
'----------------------------------------------------------
Private Function CurrentLanguage() As String
    If Me.Parent Is Nothing Then
        CurrentLanguage = ThisWorkbook.Maps.MapsLocalizer.Language
    Else
        CurrentLanguage = Me.Parent.Language
    End If
End Function


'----------------------------------------------------------
' Events (Class)
'----------------------------------------------------------

Private Sub Class_Initialize()
    Clear
End Sub

Private Sub Class_Terminate()
    Set cpParent = Nothing
    Set cdctTexts = Nothing
    Set cdctLevelsView = Nothing
End Sub
