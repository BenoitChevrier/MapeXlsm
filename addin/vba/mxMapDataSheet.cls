VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "mxMapDataSheet"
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
' Class name    : mxMapDataSheet
' Hierarchy     : ThisWorkbook > mxMaps > mxMap > mxMapDataSheet
' Purpose       : Embeds the properties and methods of a map data sheet (the sheet
'                 holding the user's data series feeding the DataShapes)
' Depends on    : mxMap, mxMapIDsHandler, mxMapsSheets, mxMapsLocalizer, mxMapSourceSheet, mxSectorShape,
'                 gpcDictionary, fmodArraysFunctions, fmodRangesFunctions
'
'------------------------------------------------------------------------------


'--------------------------------------
' Enumerations
'--------------------------------------
' Public  Enum peFCT_DTHDRS_COLINDXS                                                    : data headers array columns indexes
' Public  Enum peFCT_DTASHT_FLSTATES                                                   : how far a data sheet can feed this map
' Public  Enum peFCT_DTASHT_SHTCHGES                                                      : what changed in the data sheet since the map read it (flags)
'--------------------------------------

'--------------------------------------
' Properties
'--------------------------------------
' Parent                                mxMap                               Read-Write  : write-once
' ParentMap                             mxMap                               Read-Write  : also wires MapIDsHandler
' MapIDsHandler                         mxMapIDsHandler                     Read-Only   : set through ParentMap
'--------------------------------------

'--------------------------------------
' Methods
'--------------------------------------
' Public  GetDataArrayHeaders           (Optional ByVal sSheetName As String) As Variant: (header, column) pairs of a data sheet
' Public  GetDataArray                  (Optional ByVal sSheetName As String) As Variant: the data block as a 2D array
' Public  AddNewDataSheet               () As String                                    : creates and pre-fills a new data sheet
' Public  DataSheetFillState            (ByVal sSheetName As String, _
'                                        ByRef cEmptyHeaders As Collection) _
'                                                         As peFCT_DTASHT_FLSTATES     : how far a data sheet can feed this map, judged before it is adopted
' Public  IsDataValue                   (ByVal vValue As Variant) As Boolean            : True for a drawable cell value : not empty, and numeric
' Public  CompareWithMap                (ByRef cRenamed As Collection, _
'                                        ByRef cMoved As Collection) _
'                                                         As peFCT_DTASHT_SHTCHGES        : what changed in the data sheet since the map read it
' Public  UsedDataState                 () As String                                    : the data sheet as the map uses it, as one text
' Private RowsByKey                     (ByRef avData As Variant) As gpcDictionary      : the rows of a data array by key
' Private IsSameDataValue               (ByVal vSheet As Variant, _
'                                        ByVal vMap As Variant) As Boolean              : a sheet value and a Map>Data value are the same
' Private IsColumnAsInMap               (ByRef avData As Variant, _
'                                        ByRef dctRowByKey As gpcDictionary, _
'                                        ByVal lCol As Long, _
'                                        ByVal sTokenID As String) As Boolean           : a sheet column holds the values Map>Data holds for a token
'
' === Helpers ===
' Private DataSheetOf                   (Optional ByVal sSheetName As String) _
'                                                                   As Worksheet        : the sheet named, or the map's data sheet
' Private LastDataColumn                (ByRef sh As Worksheet) As Long                 : the last data column : the run of headers right of B1
'--------------------------------------


Option Explicit

'----- Properties variables
Private cpParent                        As mxMap
Private cpParentMap                     As mxMap
Private cpMapIDsHandler                 As mxMapIDsHandler

'----- Class constants
Private Const ciARRAYXY_DATASHEET_ROW_INIT    As Integer = 1
Private Const ciARRAYXY_DATASHEET_COL_INIT    As Integer = 2 'N.B: iDATAKEYCOLUMN in mxData.InitDataTable must equal this value


'----------------------------------------------------------
' Public enumerations
'----------------------------------------------------------

'-- Column indexes of the array returned by Me>GetDataArrayHeaders
'   N.B: 0-based, unlike the other pe_FCT_*_COLINDXS enums : this array is built from scratch, it is not a copy of a sheet block
Public Enum peFCT_DTHDRS_COLINDXS
    peFCT_DTHDRS_COLINDX_LABEL = 0       'header text read on row 1 of the data sheet
    peFCT_DTHDRS_COLINDX_COLUMN          'the column index on the data sheet
End Enum

'-- How far a data sheet can feed this map - Me>DataSheetFillState
Public Enum peFCT_DTASHT_FLSTATES
    peFCT_DTASHT_FLSTATE_FILLED = 0     'every data column holds at least one value for a main sector of the map
    peFCT_DTASHT_FLSTATE_SOMEEMPTY      'at least one data column holds none : usable, the empty columns named
    peFCT_DTASHT_FLSTATE_ALLEMPTY       'no data column holds any (or the sheet has no data column) : unusable
    peFCT_DTASHT_FLSTATE_NOKEYMATCH     'no key of column B is a main sector of the map : unusable
End Enum

'-- What changed in the data sheet since the map read it - Me>CompareWithMap ; flags, combined with Or
Public Enum peFCT_DTASHT_SHTCHGES
    peFCT_DTASHT_SHTCHGE_NONE = 0
    peFCT_DTASHT_SHTCHGE_VALUES = 1        'a value of a column in use (or a sector's key line) differs
    peFCT_DTASHT_SHTCHGE_HEADERS = 2       'a column in use was renamed, its values intact : taken over by the refresh
    peFCT_DTASHT_SHTCHGE_STRUCTURE = 4     'a column in use is gone, or replaced : the refresh is not enough
    peFCT_DTASHT_SHTCHGE_MOVED = 8         'a column in use moved, found by its header : re-pointed by the refresh
End Enum


'----------------------------------------------------------
' Properties
'----------------------------------------------------------

''''''''''''''
' Parent
''''''''''''''
Public Property Set Parent(NewParent As mxMap)
    If (cpParent Is Nothing) Or (NewParent Is Nothing) Then Set cpParent = NewParent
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
'-- Purpose       : Reads the data column headers of a data sheet (row 1, from the first data
'                   column rightwards, up to the first empty header)
'-- Prerequisites : the sheet resolves (see Me>DataSheetOf)
'-- Invoked       : mxUfCtrlEventsHDataChoice>DatActv, >ObjtCnt
'-- Args          : sSheetName - optional data sheet name (default : the map's data sheet)
'-- Returns       : 2D Variant array, 1-based rows ; columns per peFCT_DTHDRS_COLINDXS
'-- N.B           : the columns are those of Me>GetDataArray - the same run of headers
'                   (Me>LastDataColumn) : a column offered in a combo is always in the array
'-- N.B           : a sheet with no data header raises : the choice of a sheet refuses it
'                   (Me>DataSheetFillState), so meeting one here means its headers were erased since
'----------------------------------------------------------
Public Function GetDataArrayHeaders(Optional ByVal sSheetName As String) As Variant

    On Error GoTo ErrH:

Dim sh          As Worksheet
Dim lCol        As Long, lLastCol As Long
Dim av()

    Set sh = DataSheetOf(sSheetName)
    lLastCol = LastDataColumn(sh)
    If lLastCol <= ciARRAYXY_DATASHEET_COL_INIT Then Err.Raise peERR_ERRHDL_CODENBR_NODATATODISPLAY, _
        "mxMapDataSheet.GetDataArrayHeaders", _
        "The data sheet '" & sh.Name & "' has no data column : no header on row 1 from column C."

    ReDim av(1 To lLastCol - ciARRAYXY_DATASHEET_COL_INIT, peFCT_DTHDRS_COLINDX_LABEL To peFCT_DTHDRS_COLINDX_COLUMN)
    For lCol = ciARRAYXY_DATASHEET_COL_INIT + 1 To lLastCol
        av(lCol - ciARRAYXY_DATASHEET_COL_INIT, peFCT_DTHDRS_COLINDX_LABEL) = sh.Cells(ciARRAYXY_DATASHEET_ROW_INIT, lCol).Value
        av(lCol - ciARRAYXY_DATASHEET_COL_INIT, peFCT_DTHDRS_COLINDX_COLUMN) = lCol
    Next lCol

    GetDataArrayHeaders = av

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapDataSheet.GetDataArrayHeaders", Err.Description, Erl

End Function


'----------------------------------------------------------
'-- Purpose       : Reads the whole data block of a data sheet as a 2D array : from row 2 column 1,
'                   right to the last data header, down to the first row empty across the block
'-- Prerequisites : the sheet resolves (see Me>DataSheetOf)
'-- Invoked       : Me>CompareWithMap, >DataSheetFillState, >UsedDataState ; mxData>InitDataTable
'-- Args          : sSheetName = optional data sheet name (default : the map's data sheet)
'-- Returns       : 1-based 2D Variant array of the data block values ; its column index is the
'                   sheet column (the array starts at column A)
'-- N.B           : bounded by fmodRangesFunctions, never from the first cell : a hole in row 2 or in
'                   column A does not cut the block. The columns are those of Me>GetDataArrayHeaders
'----------------------------------------------------------
Public Function GetDataArray(Optional ByVal sSheetName As String) As Variant

    On Error GoTo ErrH:

Dim sh          As Worksheet

    Set sh = DataSheetOf(sSheetName)
    GetDataArray = fmodRangesFunctions.GetBlockAsArray(sh, ciARRAYXY_DATASHEET_ROW_INIT + 1, 1, 0, LastDataColumn(sh))

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapDataSheet.GetDataArray", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Creates a new data sheet from the add-in data template, names it after its
'                   codename, pre-fills it with the map's sectors (LongLabel / ParentedID) and
'                   the localized column headers, then reactivates the map sheet
'-- Prerequisites : Me>ParentMap>MapSourceSheet is bound (source settings readable)
'-- Invoked       : mxUfCtrlEventsHDataChoice>DSrcSht ; xdevSmokeTest>SmokeDrawMapWithRepresentation
'-- Args          : none
'-- Returns       : the new sheet's name (= its codename)
'----------------------------------------------------------
Public Function AddNewDataSheet(Optional ByVal bSilent As Boolean = False) As String

    On Error GoTo ErrH:

Dim oSheet      As Worksheet
Dim mxSct       As mxSector
Dim avSectIDs()
Dim lCount      As Long
Dim i           As Long, j As Long
Const iLONGLBL  As Integer = 1
Const iSOURCEID As Integer = 2

    Dim mxShtSwitchHold As mxMapsSheetSwitchByCodeHold
    Set mxShtSwitchHold = ThisWorkbook.Maps.BeginSheetSwitchByCodeHold

    Set oSheet = ThisWorkbook.Maps.MapsSheets.SetNewSheet(ActiveWorkbook, , peOBJ_MTYPES_SHTTYPE_DATA)
    oSheet.Name = oSheet.CodeName
    AddNewDataSheet = oSheet.Name

    lCount = Me.ParentMap.Sectors.Count
    If lCount = 0 Then Err.Raise peERR_ERRHDL_CODENBR_NODATATODISPLAY, "mxMapDataSheet.AddNewDataSheet", _
        "The map holds no sector : nothing to write to a data sheet."

    ReDim avSectIDs(1 To lCount, iLONGLBL To iSOURCEID)
    i = 0
    For Each mxSct In Me.ParentMap.Sectors
        i = i + 1
        avSectIDs(i, iLONGLBL) = mxSct.LongLabel 'column A
        avSectIDs(i, iSOURCEID) = mxSct.SourceID  'column B - the key column
    Next mxSct

'---- alphabetical by label
    avSectIDs = fmodArraysFunctions.SortedRowsByTextColumn(avSectIDs, 1)

    Application.ScreenUpdating = False

'---- Writes keys to sheet
    oSheet.Columns(ciARRAYXY_DATASHEET_COL_INIT).NumberFormat = "@"
    oSheet.Range(oSheet.Cells(ciARRAYXY_DATASHEET_ROW_INIT + 1, 1), _
                 oSheet.Cells(ciARRAYXY_DATASHEET_ROW_INIT + lCount, 2)).Value = avSectIDs
    
    Dim avTmp()
    avTmp = Array( _
        "WKS_DTASHEET_CLL_VLUE_COLUMNHEADERLONGLABEL", _
        "WKS_DTASHEET_CLL_VLUE_COLUMNHEADERPARENTEDID", _
        "WKS_DTASHEET_CLL_VLUE_COLUMNHEADERDATA1", _
        "WKS_DTASHEET_CLL_VLUE_COLUMNHEADERDATA2", _
        "WKS_DTASHEET_CLL_VLUE_COLUMNHEADERDATA3")
    For i = LBound(avTmp) To UBound(avTmp)
        With oSheet.Cells(1, i + 1)  'N.B: range constants
            .Value = ThisWorkbook.Maps.MapsLocalizer.GetText(avTmp(i))
            .HorizontalAlignment = xlCenter
            .VerticalAlignment = xlCenter
            .WrapText = True
            .ShrinkToFit = False
        End With
    Next
        
    oSheet.Cells(ciARRAYXY_DATASHEET_ROW_INIT + 1, ciARRAYXY_DATASHEET_COL_INIT + 1).Activate
    Me.Parent.MapSheet.Activate

    Application.ScreenUpdating = True

    If Not bSilent Then _
      MsgBox ThisWorkbook.Maps.MapsLocalizer.GetText("UFM_UFDCHOIC_MSG_TEXT_NEWDATASHEETADDED"), vbInformation
    
    Exit Function
    
ErrH:
    Application.ScreenUpdating = True
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapDataSheet.AddNewDataSheet", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Judges how far a data sheet can feed this map, before it is adopted
'-- Prerequisites : the sheet resolves (see Me>DataSheetOf) ; the map's sector shapes are drawn
'-- Invoked       : mxUfCtrlEventsHDataChoice>IsDataSheetAccepted
'-- Args          : sSheetName    - the data sheet name
'                   cEmptyHeaders - ByRef, out : the headers of the data columns that hold no value,
'                                   in sheet order ; filled for peFCT_DTASHT_FLSTATE_SOMEEMPTY only
'-- Returns       : a peFCT_DTASHT_FLSTATES
'-- N.B           : only the rows whose key (column B) is a main sector of the map count : a value
'                   for a sector the map does not draw feeds nothing. The keys are compared as text,
'                   the way mxData>InitDataTable pairs them
'-- N.B           : a value is what Me>IsDataValue accepts - the very test InitDataTable applies, so a
'                   column judged empty here is a column that would draw nothing
'----------------------------------------------------------
Public Function DataSheetFillState( _
    ByVal sSheetName As String, _
    ByRef cEmptyHeaders As Collection) As peFCT_DTASHT_FLSTATES

    On Error GoTo ErrH:

Dim sh              As Worksheet
Dim dctMainKeys     As gpcDictionary
Dim mxSctShp        As mxSectorShape
Dim avData          As Variant
Dim abFilled()      As Boolean
Dim bKeyMatch       As Boolean
Dim lLastCol        As Long, lCol As Long, lFilled As Long
Dim i               As Long

    Set cEmptyHeaders = New Collection
    Set sh = DataSheetOf(sSheetName)
    lLastCol = LastDataColumn(sh)
    avData = GetDataArray(sSheetName)

'---- the keys that matter : the main sectors of the map
    Set dctMainKeys = New gpcDictionary
    For Each mxSctShp In Me.ParentMap.SectorShapes
        If mxSctShp.IsMain Then dctMainKeys(CStr(mxSctShp.SectorSourceID)) = Empty
    Next mxSctShp

'---- which data columns hold at least one value on a row of the map
    If lLastCol > ciARRAYXY_DATASHEET_COL_INIT Then ReDim abFilled(ciARRAYXY_DATASHEET_COL_INIT + 1 To lLastCol)
    For i = LBound(avData, 1) To UBound(avData, 1)
        If dctMainKeys.Exists(CStr(avData(i, ciARRAYXY_DATASHEET_COL_INIT))) Then
            bKeyMatch = True
            For lCol = ciARRAYXY_DATASHEET_COL_INIT + 1 To lLastCol
                If Not abFilled(lCol) Then abFilled(lCol) = IsDataValue(avData(i, lCol))
            Next lCol
        End If
    Next i

    If Not bKeyMatch Then
        DataSheetFillState = peFCT_DTASHT_FLSTATE_NOKEYMATCH
        Exit Function
    End If

    For lCol = ciARRAYXY_DATASHEET_COL_INIT + 1 To lLastCol
        If abFilled(lCol) Then
            lFilled = lFilled + 1
        Else
            cEmptyHeaders.Add CStr(sh.Cells(ciARRAYXY_DATASHEET_ROW_INIT, lCol).Value)
        End If
    Next lCol

    Select Case True
    Case lFilled = 0                    'no data column, or none holding a value
        Set cEmptyHeaders = New Collection
        DataSheetFillState = peFCT_DTASHT_FLSTATE_ALLEMPTY
    Case cEmptyHeaders.Count > 0
        DataSheetFillState = peFCT_DTASHT_FLSTATE_SOMEEMPTY
    Case Else
        DataSheetFillState = peFCT_DTASHT_FLSTATE_FILLED
    End Select

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapDataSheet.DataSheetFillState", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : True when a data sheet cell holds a value a map can draw : not empty, and numeric
'-- Prerequisites : none
'-- Invoked       : Me>DataSheetFillState, >CompareWithMap ; mxData>InitDataTable
'-- Args          : vValue - the cell value, as read into an array
'-- Returns       : True for a drawable value
'-- N.B           : IsNumeric(Empty) is True in VBA : an empty cell must be excluded first, or it reads as
'                   0 and colors its sector like a real zero
'----------------------------------------------------------
Public Function IsDataValue(ByVal vValue As Variant) As Boolean

    On Error GoTo ErrH:

    If IsEmpty(vValue) Then Exit Function
    IsDataValue = IsNumeric(vValue)

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapDataSheet.IsDataValue", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Compares the map's data sheet with what the map drew from it (Map>Data and the
'                   data tokens), over what the map uses only : the columns its tokens point at, their
'                   headers, and their values for the main sectors
'-- Prerequisites : Me>Parent>DataSheet resolves ; Map>Data is loaded
'-- Invoked       : mxMap>UpdateDataAndDShapes ; mxMaps>CheckDataSheetAgainstMap ;
'                   ufDataChoice>IsDataSheetChangedSinceMap
'-- Args          : cRenamed - ByRef, out : one Array(TokenID, new header) per renamed header
'                   cMoved   - ByRef, out : one Array(TokenID, new column) per moved column
'-- Returns       : peFCT_DTASHT_SHTCHGES flags, combined with Or ; peFCT_DTASHT_SHTCHGE_NONE when identical
'-- N.B           : a column is found by its header first, its index second :
'                   > the header is there, at the token's index : in place
'                   > the header is there, elsewhere : moved (a column inserted or deleted before it)
'                   > the header is gone, and the column at the token's index holds the very values the
'                     map holds : renamed, the values are the proof
'                   > the header is gone, and the values differ or the column is gone : structure. It is
'                     never guessed, the user is sent to "Data types and data"
'-- N.B           : values are compared the way mxData>InitDataTable reads them : a drawable value
'                   (Me>IsDataValue) as a Double, anything else as the not-defined sentinel - a sector
'                   absent from the sheet included
'----------------------------------------------------------
Public Function CompareWithMap(ByRef cRenamed As Collection, ByRef cMoved As Collection) As peFCT_DTASHT_SHTCHGES

    On Error GoTo ErrH:

Dim sh              As Worksheet
Dim dctRowByKey     As gpcDictionary
Dim dctColByHeader  As gpcDictionary
Dim mxDShpType      As mxDataShapeType
Dim mxToken         As mxDataShapeTypeToken
Dim avData          As Variant
Dim sHeader         As String
Dim lLastCol        As Long, lCol As Long, lFound As Long, lValuesCol As Long
Dim eChanges        As peFCT_DTASHT_SHTCHGES

    Set cRenamed = New Collection
    Set cMoved = New Collection
    Set sh = DataSheetOf()
    lLastCol = LastDataColumn(sh)
    avData = Me.GetDataArray

'---- the sheet rows by key, and its data columns by header
    Set dctRowByKey = RowsByKey(avData)
    Set dctColByHeader = New gpcDictionary
    For lCol = ciARRAYXY_DATASHEET_COL_INIT + 1 To lLastCol
        sHeader = CStr(sh.Cells(ciARRAYXY_DATASHEET_ROW_INIT, lCol).Value)
        If Not dctColByHeader.Exists(sHeader) Then dctColByHeader(sHeader) = lCol
    Next lCol

'---- every data token of the map
    For Each mxDShpType In Me.ParentMap.DataShapeTypes
        For Each mxToken In mxDShpType.Tokens
            If mxToken.IsUsedForCalculations Then

            '-- its column, by header first
                lCol = mxToken.DataColumnIndexInSource
                lFound = 0
                If dctColByHeader.Exists(mxToken.DataLabel) Then lFound = dctColByHeader(mxToken.DataLabel)
                lValuesCol = 0
                If lFound = lCol Then
                    lValuesCol = lCol                                               'in place
                ElseIf lFound > 0 Then
                    eChanges = eChanges Or peFCT_DTASHT_SHTCHGE_MOVED
                    cMoved.Add Array(mxToken.TokenID, lFound)
                    lValuesCol = lFound
                ElseIf lCol <= lLastCol Then
                    If IsColumnAsInMap(avData, dctRowByKey, lCol, mxToken.TokenID) Then
                        eChanges = eChanges Or peFCT_DTASHT_SHTCHGE_HEADERS           'renamed : same values
                        cRenamed.Add Array(mxToken.TokenID, CStr(sh.Cells(ciARRAYXY_DATASHEET_ROW_INIT, lCol).Value))
                    Else
                        eChanges = eChanges Or peFCT_DTASHT_SHTCHGE_STRUCTURE         'replaced : never guessed
                    End If
                Else
                    eChanges = eChanges Or peFCT_DTASHT_SHTCHGE_STRUCTURE             'gone
                End If

            '-- its values, where its column is - while no value change is known yet
                If lValuesCol > 0 And (eChanges And peFCT_DTASHT_SHTCHGE_VALUES) = 0 Then
                    If Not IsColumnAsInMap(avData, dctRowByKey, lValuesCol, mxToken.TokenID) Then _
                        eChanges = eChanges Or peFCT_DTASHT_SHTCHGE_VALUES
                End If

            End If
        Next mxToken
    Next mxDShpType

    CompareWithMap = eChanges

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapDataSheet.CompareWithMap", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : The state of the data sheet as the map uses it, as one text : for every data token,
'                   its column, the header found there, and the value of every main sector - the very
'                   scope of Me>CompareWithMap
'-- Prerequisites : Me>Parent>DataSheet resolves
'-- Invoked       : mxMaps>CheckDataSheetAgainstMap
'-- Args          : none
'-- Returns       : the state text ; two equal texts mean an unchanged sheet, for what the map uses
'-- N.B           : kept as text, not hashed : fmodCryptoFunctions only takes single-byte text, and a
'                   header may hold any character. A few kilobytes per map, compared once per activation
'----------------------------------------------------------
Public Function UsedDataState() As String

    On Error GoTo ErrH:

Dim sh              As Worksheet
Dim dctRowByKey     As gpcDictionary
Dim mxDShpType      As mxDataShapeType
Dim mxToken         As mxDataShapeTypeToken
Dim mxSctShp        As Variant
Dim avData          As Variant
Dim sState          As String, sKey As String, sValue As String
Dim lLastCol        As Long, lCol As Long

    Set sh = DataSheetOf()
    lLastCol = LastDataColumn(sh)
    avData = Me.GetDataArray
    Set dctRowByKey = RowsByKey(avData)

    For Each mxDShpType In Me.ParentMap.DataShapeTypes
        For Each mxToken In mxDShpType.Tokens
            If mxToken.IsUsedForCalculations Then
                lCol = mxToken.DataColumnIndexInSource
                sState = sState & vbLf & "#" & lCol
                If lCol <= lLastCol Then
                    sState = sState & "|" & CStr(sh.Cells(ciARRAYXY_DATASHEET_ROW_INIT, lCol).Value)
                    For Each mxSctShp In Me.ParentMap.SectorShapes
                        If mxSctShp.IsMain Then
                            sKey = CStr(mxSctShp.SectorSourceID)
                            sValue = vbNullString
                            If dctRowByKey.Exists(sKey) Then sValue = CStr(avData(dctRowByKey(sKey), lCol))
                            sState = sState & "|" & sKey & "=" & sValue
                        End If
                    Next mxSctShp
                End If
            End If
        Next mxToken
    Next mxDShpType

    UsedDataState = sState

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapDataSheet.UsedDataState", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : True when a value read in the data sheet and a value held by Map>Data are the same :
'                   two numbers equal, or the same text (the not-defined sentinel)
'-- Prerequisites : none
'-- Invoked       : Me>CompareWithMap
'-- Args          : vSheet - the sheet value, as CompareWithMap normalized it ; vMap - the Map>Data value
'-- Returns       : True when equal
'-- N.B           : the sentinel is a localized text : after an interface language change, a not-defined
'                   value compares different - a refresh is then proposed for nothing, never missed
'----------------------------------------------------------
Private Function IsSameDataValue(ByVal vSheet As Variant, ByVal vMap As Variant) As Boolean

    On Error GoTo ErrH:

    If IsNumeric(vSheet) And IsNumeric(vMap) Then
        IsSameDataValue = (CDbl(vSheet) = CDbl(vMap))
    Else
        IsSameDataValue = (CStr(vSheet) = CStr(vMap))
    End If

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapDataSheet.IsSameDataValue", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : True when a sheet column holds, for every main sector of the map, the value Map>Data
'                   holds for a token
'-- Prerequisites : avData and dctRowByKey come from Me>GetDataArray and Me>RowsByKey ; lCol is within avData
'-- Invoked       : Me>CompareWithMap
'-- Args          : avData - the data block ; dctRowByKey - its rows by key ; lCol - the sheet column ;
'                   sTokenID - the token whose Map>Data list is compared
'-- Returns       : True when every value is the same
'-- N.B           : a sheet value is normalized the way mxData>InitDataTable reads it : a drawable value
'                   (Me>IsDataValue) as a Double, anything else - an absent sector included - as the
'                   not-defined sentinel
'----------------------------------------------------------
Private Function IsColumnAsInMap( _
    ByRef avData As Variant, _
    ByRef dctRowByKey As gpcDictionary, _
    ByVal lCol As Long, _
    ByVal sTokenID As String) As Boolean

    On Error GoTo ErrH:

Dim mxSctShp        As Variant
Dim vSheet          As Variant
Dim sNotDefined     As String, sKey As String

    sNotDefined = ThisWorkbook.Maps.MapsLocalizer.GetText("WKS_DTASHEET_CLL_VLUE_NOTDEFINED")
    For Each mxSctShp In Me.ParentMap.SectorShapes
        If mxSctShp.IsMain Then
            sKey = CStr(mxSctShp.SectorSourceID)
            vSheet = sNotDefined
            If dctRowByKey.Exists(sKey) Then
                If IsDataValue(avData(dctRowByKey(sKey), lCol)) Then vSheet = CDbl(avData(dctRowByKey(sKey), lCol))
            End If
            If Not IsSameDataValue(vSheet, Me.ParentMap.Data(sTokenID, sKey)) Then Exit Function
        End If
    Next mxSctShp
    IsColumnAsInMap = True

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapDataSheet.IsColumnAsInMap", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : The data sheet a reader works on : the one named, or the map's own
'-- Prerequisites : sSheetName names a sheet of ActiveWorkbook when given ; Me>Parent>DataSheet
'                   resolves otherwise
'-- Invoked       : Me>GetDataArrayHeaders, >GetDataArray, >DataSheetFillState, >CompareWithMap, >UsedDataState
'-- Args          : sSheetName - optional data sheet name (default : the map's data sheet)
'-- Returns       : the worksheet
'----------------------------------------------------------
Private Function DataSheetOf(Optional ByVal sSheetName As String) As Worksheet

    On Error GoTo ErrH:

    If sSheetName = vbNullString Then
        Set DataSheetOf = Me.Parent.DataSheet
    Else
        Set DataSheetOf = ThisWorkbook.Maps.MapsSheets.SetSheet(ActiveWorkbook, sSheetName)
    End If

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapDataSheet.DataSheetOf", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : The last data column of a data sheet : the run of headers right of the key
'                   header (B1), up to the first empty one
'-- Prerequisites : none
'-- Invoked       : Me>GetDataArrayHeaders, >GetDataArray, >DataSheetFillState, >CompareWithMap, >UsedDataState
'-- Args          : sh - the data sheet
'-- Returns       : the column ; ciARRAYXY_DATASHEET_COL_INIT when the sheet has no data header
'-- N.B           : the one place the data columns are bounded : the combos, the array and the
'                   fill check all read the same columns
'----------------------------------------------------------
Private Function LastDataColumn(ByRef sh As Worksheet) As Long

    On Error GoTo ErrH:

    LastDataColumn = fmodRangesFunctions.LastRunColumn(sh.Cells(ciARRAYXY_DATASHEET_ROW_INIT, ciARRAYXY_DATASHEET_COL_INIT))

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapDataSheet.LastDataColumn", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : The rows of a data array by key (column B, as text) - the pairing mxData>InitDataTable uses
'-- Prerequisites : avData comes from Me>GetDataArray
'-- Invoked       : Me>CompareWithMap, >UsedDataState
'-- Args          : avData - the data block of a data sheet
'-- Returns       : a dictionary key -> row index
'----------------------------------------------------------
Private Function RowsByKey(ByRef avData As Variant) As gpcDictionary

    On Error GoTo ErrH:

Dim dct     As gpcDictionary
Dim i       As Long

    Set dct = New gpcDictionary
    For i = LBound(avData, 1) To UBound(avData, 1)
        dct(CStr(avData(i, ciARRAYXY_DATASHEET_COL_INIT))) = i
    Next i
    Set RowsByKey = dct

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapDataSheet.RowsByKey", Err.Description, Erl

End Function


