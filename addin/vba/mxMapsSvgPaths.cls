VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "mxMapsSvgPaths"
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
' Class name    : mxMapsSvgPaths
' Hierarchy     : ThisWorkbook > mxMaps > mxMapsSvgPaths
' Purpose       : Turns the outline of a sector, as the map source stores it, into the list of points
'                 Excel draws a freeform from. It is the only place in the product that reads the path
'                 syntax : the drawer (mxMapShapesDrawer>DrawFreeForm) and the anchor computation
'                 (Me>GetAnchorPoint) both take their points from here, so that a data shape is anchored
'                 on exactly what is drawn. It keeps no state and belongs to no map
' Depends on    : fmodErrorsFunctions, fmodArraysFunctions
'
' Vocabulary    :
'   path        The outline of one sector, held in the COORD column of the map source. It is written
'               in the SVG path syntax : command letters, each followed by its numbers. For instance
'                   M 10 20  l 20 0  0 20  z   m 40 30  h 5  v 5  z
'               "M 10 20" puts the pen down at (10,20) ; "l 20 0" draws a line 20 to the right of the
'               current point ; "z" draws the line back to where the outline started. A long path is
'               split over several rows of the source.
'   Token       One item of the path once it is cut up : a command letter (kept as a String) or a
'               number (kept as a Double).
'   Sub-path    One closed outline within the path. Each move command (M, m, or the W this class
'               writes itself) starts a new one. A sector with islands has several ; the example
'               above has two. An Excel freeform cannot be made of several pieces : the drawer makes
'               one freeform per sub-path.
'   Node        One point of a sub-path, in the sense Excel gives the word (Shape.Nodes). The first
'               node is the start point, the one FreeformBuilder is created on. Every following node
'               is one segment drawn from the previous point : a straight line to a point, or a Bezier
'               curve to a point, bent by two control points. The segment that closes the outline
'               back onto the start is a node too.
'   Outline     The polygon a sub-path really draws : the points its nodes reach, each curve
'               replaced by points taken on it (Me>SubPathOutline). A curve read as its chord would
'               lose its bulge : a small island drawn with two curves would have no area at all.
'   Anchor      The point of a sector a data shape is centred on : the centre of gravity of its
'   point       largest sub-path's outline, or, when that centre falls outside it (a concave outline),
'               the point inside it farthest from its edges (Me>GetAnchorPoint).
'
' The three steps, one method each, then the anchor point :
'   MergeCoordRows   the sector's rows in the source  -> one path, as a string
'   PathTokens       the path                         -> its tokens
'   PathToSubPaths   the tokens                       -> the sub-paths, with every point absolute and
'                    explicit : the shortcuts of the SVG syntax are resolved there, so that the caller
'                    only reads plain points. On the example :
'                      sub-path 1 : start (10,20), line to (30,20), line to (30,40), line to (10,20)
'                      sub-path 2 : start (50,50), line to (55,50), line to (55,55), line to (50,50)
'                    ("m 40 30" is relative : after the "z", the pen is back on (10,20))
'   GetAnchorPoint   the sub-paths                    -> the anchor point. On the example : (23.3,26.7),
'                    the centre of gravity of sub-path 1 - a triangle, the larger of the two
'
' A sub-path, as PathToSubPaths returns it, is a Double array (row, node) : one column per node,
' column 0 being the start. Its rows are named by the enumeration peOBJ_SVGPTH_NODEROWS : the node's
' type, the point the node reaches (X and Y, whatever the type), and for a curve its two control
' points. A drawer reads the columns in order ; the anchor computation reads its outline.
'
'------------------------------------------------------------------------------


'--------------------------------------
' Enumerations
'--------------------------------------
' Public  Enum peOBJ_SVGPTH_NDETYPES                                                  : what a node is - the start, a line, a curve
' Public  Enum peOBJ_SVGPTH_NODEROWS                                                   : the rows of a sub-path array
' Private Enum ceARR_SVGPTH_ROW_POLECELL                                              : the rows of the cells array of the pole's search
'--------------------------------------

'--------------------------------------
' Methods
'--------------------------------------
' Public  MergeCoordRows            (ByRef asRows() As String) As String        : a sector's rows in the source -> one path
' Public  PathTokens                (ByVal sPath As String) As Variant          : a path -> its tokens, 0-based (Double numbers, String commands)
' Public  PathToSubPaths            (ByRef avTokens As Variant) As Collection   : the tokens -> the sub-paths, absolute and explicit (one Double array each)
' Public  GetAnchorPoint            (ByVal cSubPaths As Collection, _
'                                    ByRef dblX As Double, ByRef dblY As Double, _
'                                    Optional ByRef bIsCentroid As Boolean)     : the sub-paths -> the anchor point, in SVG coordinates
' Public  DropTinySubPaths          (ByVal cSubPaths As Collection, _
'                                    ByVal dblMinSize As Double) As Collection  : the sub-paths whose larger side reaches a minimum, the largest one in any case
' Public  DropContainedSubPaths     (ByVal cSubPaths As Collection) As Collection  : the sub-paths lying inside no larger sub-path of the path, the largest one in any case
' Private AddNode                   (ByRef adNodes() As Double, _
'                                    ByRef lNodesCount As Long, _
'                                    ByVal eType As peOBJ_SVGPTH_NDETYPES, _
'                                    ByVal dblX As Double, ByVal dblY As Double, _
'                                    Optional control points)                   : appends one node to the sub-path being built
' Private StoreSubPath              (ByRef adNodes() As Double, _
'                                    ByRef lNodesCount As Long, _
'                                    ByRef bSubPathOpen As Boolean, _
'                                    ByVal cSubPaths As Collection)             : the sub-path being built is complete : stores it, starts afresh
' Private SubPathOutline            (ByRef adNodes() As Double) As Double()     : a sub-path -> its outline, the curves made of points on them
' Private SubPathAreaCentroid       (ByRef adOutline() As Double, ByRef dblArea As Double, _
'                                    ByRef dblCentroidX, dblCentroidY As Double) : a sub-path's signed area and its centre of gravity
' Private IsPointInSubPath          (ByRef adOutline() As Double, _
'                                    ByVal dblX, dblY As Double) As Boolean     : a point inside a sub-path ?
' Private SubPathSignedDistance     (ByRef adOutline() As Double, _
'                                    ByVal dblX, dblY As Double) As Double      : a point's distance to the outline, positive inside
' Private SubPathPoleOfInaccessibility (ByRef adOutline() As Double, ByVal dblArea As Double, _
'                                    ByRef dblX, dblY As Double)                : the point inside farthest from the outline
' Private AddPoleCell               (ByRef adCells() As Double, ByRef lCellsCount As Long, _
'                                    ByRef adOutline() As Double, _
'                                    ByVal dblX, dblY, dblHalf As Double)       : one more cell for the pole's search
'--------------------------------------

Option Explicit

'----------------------------------------------------------
' Public enumerations
'----------------------------------------------------------

'-- What a node is (row peOBJ_SVGPTH_NODEROW_TYPE of a sub-path)
Public Enum peOBJ_SVGPTH_NDETYPES
    peOBJ_SVGPTH_NDETYPE_START = 0            'the point the outline starts from
    peOBJ_SVGPTH_NDETYPE_LINE = 1             'a straight line from the previous point
    peOBJ_SVGPTH_NDETYPE_CURVE = 2            'a Bezier curve from the previous point, bent by two control points
End Enum

'-- The rows of a sub-path array : one column per node, these rows in each column
Public Enum peOBJ_SVGPTH_NODEROWS
    peOBJ_SVGPTH_NODEROW_TYPE = 0              'the node's type (peOBJ_SVGPTH_NDETYPES)
    peOBJ_SVGPTH_NODEROW_X = 1                 'the point the node reaches - for every type
    peOBJ_SVGPTH_NODEROW_Y = 2
    peOBJ_SVGPTH_NODEROW_CTRL1X = 3            'a curve's first control point ; 0 for a start or a line
    peOBJ_SVGPTH_NODEROW_CTRL1Y = 4
    peOBJ_SVGPTH_NODEROW_CTRL2X = 5            'a curve's second control point ; 0 for a start or a line
    peOBJ_SVGPTH_NODEROW_CTRL2Y = 6
End Enum

'----------------------------------------------------------
' Private enumerations
'----------------------------------------------------------

'-- The rows of the cells array of the pole's search (Me>SubPathPoleOfInaccessibility) : one column per cell
Private Enum ceARR_SVGPTH_ROW_POLECELL
    ceARR_SVGPTH_ROW_POLECELL_X = 0             'the cell's centre
    ceARR_SVGPTH_ROW_POLECELL_Y = 1
    ceARR_SVGPTH_ROW_POLECELL_HALF = 2          'half its side
    ceARR_SVGPTH_ROW_POLECELL_DISTANCE = 3      'its centre's distance to the outline, positive inside
    ceARR_SVGPTH_ROW_POLECELL_POTENTIAL = 4     'the farthest from the outline any point of the cell could lie
End Enum

'-- The room a new sub-path array is given, in nodes ; it doubles whenever it is full (Me>AddNode)
Private Const clSVGPATH_INITIALCAPACITY     As Long = 64


'----------------------------------------------------------
'-- Purpose       : Joins the rows a sector's path is split over in the source into one path
'-- Prerequisites : asRows holds the rows in the source's order
'-- Invoked       : mxMapShapesDrawer>GetCoordinates
'-- Args          : asRows - the COORD value of each of the sector's rows
'-- Returns       : the whole path
'-- N.B           : a row's first character says how it joins the previous ones :
'                   - "&" : the row continues the previous one, cut by the length limit of a cell
'                     (mxMapsSvgImport>SplitCoord). The "&" is dropped and the row glued as it is ;
'                   - "M" / "W" : the row is a sub-path of its own, starting at an absolute point.
'                     It is appended after a space ;
'                   - "m x y dx dy ..." : a sub-path of its own, whose first pair is absolute and the next
'                     ones relative. Glued after other rows, "m" would make the first pair relative too
'                     (Me>PathToSubPaths) : it is rewritten "W x y l dx dy ...", "W" being this class's own
'                     marker of an absolute start. The first row keeps its "m". The trailing space of a row
'                     is kept, or a "&" row glued after it would stick two numbers together ;
'                   - anything else raises : the row would vanish from the drawing with nothing said.
'                   A sector held in one row is returned as it is
'----------------------------------------------------------
Public Function MergeCoordRows(ByRef asRows() As String) As String

    On Error GoTo ErrH:

Dim sPath       As String
Dim sRow        As String
Dim asFirstPair() As String
Dim lRow        As Long

    If UBound(asRows) > LBound(asRows) Then
        For lRow = LBound(asRows) To UBound(asRows)

            Select Case Left(asRows(lRow), 1)

            '-- the continuation of the previous row
                Case "&"
                    sRow = Right(asRows(lRow), Len(asRows(lRow)) - 1)
                    sPath = sPath & sRow

            '-- a sub-path of its own, absolute start then relative lines : "m x y dx dy" -> "W x y l dx dy"
                Case "m"
                    If lRow = LBound(asRows) Then
                        sPath = asRows(lRow)
                    Else
'- the first pair is read as two numbers, whatever separates them (a space or a comma,
'  single or repeated) : the "l" goes right after the second one. LTrim, not Trim : the
'  trailing space must stay for a "&" row glued after (see the header)
                        sRow = LTrim$(Replace(Mid$(asRows(lRow), 2), ",", " "))
                        Do While InStr(sRow, "  ") > 0: sRow = Replace(sRow, "  ", " "): Loop
                        asFirstPair = Split(sRow, " ", 3)
                        If UBound(asFirstPair) = 2 Then
                            If Left$(asFirstPair(2), 1) Like "[0-9.+-]" Then _
                                sRow = asFirstPair(0) & " " & asFirstPair(1) & " l " & asFirstPair(2)
                        End If
                        sPath = sPath & " W " & sRow
                    End If

            '-- a sub-path of its own, absolute : appended after a space
                Case "M", "W"
                    sPath = sPath _
                        & IIf(sPath = vbNullString, vbNullString, " ") _
                        & asRows(lRow) _
                        & IIf(lRow < UBound(asRows), " ", vbNullString)

            '-- a row that fits none of the cases above
                Case Else
                    Err.Raise peERR_ERRHDL_CODENBR_SVGPATHROWMALFORMED, "mxMapsSvgPaths.MergeCoordRows", _
                              "Row " & lRow - LBound(asRows) + 1 & " of " & UBound(asRows) - LBound(asRows) + 1 & _
                              " starts with '" & Left(asRows(lRow), 1) & "' : expected &, m, M or W"

            End Select

        Next lRow
    Else
        sPath = asRows(LBound(asRows))
    End If

    MergeCoordRows = sPath

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsSvgPaths.MergeCoordRows", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Cuts a path into its tokens : every command letter and every number becomes one
'                   item of the array returned
'-- Prerequisites : sPath is not empty (the caller says which sector is at fault when it is)
'-- Invoked       : mxMapShapesDrawer>GetCoordinates
'-- Args          : sPath - the whole path (Me>MergeCoordRows)
'-- Returns       : a 0-based Variant array : the numbers as Doubles, the command letters as Strings
'-- N.B           : two passes. The first puts a space around every letter and turns every comma into a
'                   space, so that a Split on the spaces gives the tokens ("l20,0" as well as "l 20 0") ;
'                   "e" and "E" stay inside a number, as an exponent. It works on the string's bytes, for
'                   speed : two bytes per character, the ASCII code in the first one
'-- N.B           : the second pass drops the empty items and converts the numbers. A token is a number
'                   when it starts with a digit, a sign or a point ; never IsNumeric, which follows the
'                   machine's settings. Val always reads the point, as an SVG writes it
'----------------------------------------------------------
Public Function PathTokens(ByVal sPath As String) As Variant

    On Error GoTo ErrH:

Dim abSource()      As Byte
Dim abSpaced()      As Byte
Dim asPieces()      As String
Dim avTokens()      As Variant
Dim lSourceByte     As Long
Dim lSpacedByte     As Long
Dim iCharCode       As Long
Dim lLastToken      As Long
Dim lPiece          As Long

'---- First pass : a space around every letter, a space for every comma
    abSource = sPath
    ReDim abSpaced(0 To (UBound(abSource) + 1) * 3 - 1)         'the worst case : every character a letter, 3 for 1
    lSpacedByte = 0
    For lSourceByte = 0 To UBound(abSource) Step 2
        iCharCode = abSource(lSourceByte)
        If iCharCode = 44 Then                                  'a comma : a space instead
            abSpaced(lSpacedByte) = 32: lSpacedByte = lSpacedByte + 2
        ElseIf ((iCharCode >= 65 And iCharCode <= 90) Or (iCharCode >= 97 And iCharCode <= 122)) _
               And iCharCode <> 101 And iCharCode <> 69 Then    'a letter, but not e / E : space, letter, space
            abSpaced(lSpacedByte) = 32: lSpacedByte = lSpacedByte + 2
            abSpaced(lSpacedByte) = iCharCode: abSpaced(lSpacedByte + 1) = abSource(lSourceByte + 1)
            lSpacedByte = lSpacedByte + 2
            abSpaced(lSpacedByte) = 32: lSpacedByte = lSpacedByte + 2
        Else                                                    'anything else : copied
            abSpaced(lSpacedByte) = iCharCode: abSpaced(lSpacedByte + 1) = abSource(lSourceByte + 1)
            lSpacedByte = lSpacedByte + 2
        End If
    Next lSourceByte
    ReDim Preserve abSpaced(0 To lSpacedByte - 1)
    sPath = abSpaced

'---- Second pass : the pieces between the spaces, the empty ones dropped, the numbers converted
    asPieces = Split(sPath, " ")
    ReDim avTokens(LBound(asPieces) To UBound(asPieces))
    lLastToken = LBound(asPieces) - 1
    For lPiece = LBound(asPieces) To UBound(asPieces)
        If Len(asPieces(lPiece)) > 0 Then
            lLastToken = lLastToken + 1
            iCharCode = Asc(asPieces(lPiece))
            If (iCharCode >= 48 And iCharCode <= 57) Or iCharCode = 45 Or iCharCode = 43 Or iCharCode = 46 Then
                avTokens(lLastToken) = Val(asPieces(lPiece))    'a digit, "-", "+" or "." : a number
            Else
                avTokens(lLastToken) = asPieces(lPiece)         'a command letter
            End If
        End If
    Next lPiece
    ReDim Preserve avTokens(LBound(asPieces) To lLastToken)

    PathTokens = avTokens

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsSvgPaths.PathTokens", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Reads the tokens of a path into its sub-paths, every point absolute and explicit : the
'                   caller gets plain points, and never meets a shortcut of the SVG syntax
'-- Prerequisites : avTokens comes from Me>PathTokens
'-- Invoked       : mxMapShapesDrawer>DrawFreeForm
'-- Args          : avTokens - the path's tokens
'-- Returns       : a Collection of sub-paths, in the path's order ; each one a Double array (row, node)
'                   - see the class header and peOBJ_SVGPTH_NODEROWS. Its first column is the start, its
'                   last one the line back onto the start
'-- N.B           : the shortcuts are resolved command by command :
'                   - a capital letter gives absolute points, a small letter points relative to the
'                     current one ;
'                   - "H" / "h" give x only, "V" / "v" y only : the other one is the current one's ;
'                   - a number where a letter is expected repeats the last command ; after a move, it goes
'                     on as lines, relative after "m", absolute after "M" and "W" ;
'                   - "z" adds the line back onto the start, and the pen goes back there too ;
'                   - "M" and "W" start a sub-path at an absolute point ("W" : Me>MergeCoordRows), "m" at a
'                     point relative to the pen, except as the path's very first command ;
'                   - a move, or the end of the tokens, closes a sub-path still open.
'                   Commands read : M m W L l C c H h V v z Z. Any other letter raises, with the token's
'                   position and its neighbours, which mxMapSourceSheet>TestDrawSector shows
'----------------------------------------------------------
Public Function PathToSubPaths(ByRef avTokens As Variant) As Collection

    On Error GoTo ErrH:

Dim cSubPaths       As Collection
Dim adNodes()       As Double
Dim lNodesCount     As Long
Dim bSubPathOpen    As Boolean
Dim lToken          As Long
Dim lFirstToken     As Long
Dim lLastToken      As Long
Dim vToken          As Variant
Dim sCommand        As String
Dim sLastCommand    As String
Dim dblCurrentX     As Double, dblCurrentY As Double
Dim dblStartX       As Double, dblStartY As Double

    Set cSubPaths = New Collection
    lFirstToken = LBound(avTokens): lLastToken = UBound(avTokens)
    lToken = lFirstToken

    Do
        vToken = avTokens(lToken)

    '-- The command to apply. A number in place of a letter repeats the last command - after a move,
    '   as lines. lToken steps back by one, so that every command below reads its numbers from
    '   lToken + 1 on, as if the letter were there
        If VarType(vToken) <> vbString Then
            Select Case sLastCommand
                Case "m":   sCommand = "l"
                Case "M":   sCommand = "L"              'after "W" too : "W" records itself as "M"
                Case Else:  sCommand = sLastCommand
            End Select
            lToken = lToken - 1
        Else
            sCommand = vToken
        End If

        Select Case sCommand

    '-- "M", "W" : a new sub-path, at an absolute point. The previous one, if still open, is closed first
        Case "M", "W"
            If lToken <> lFirstToken And (LCase(sLastCommand) <> "z" And sLastCommand <> vbNullString) Then
                AddNode adNodes, lNodesCount, peOBJ_SVGPTH_NDETYPE_LINE, dblStartX, dblStartY
                StoreSubPath adNodes, lNodesCount, bSubPathOpen, cSubPaths
                sLastCommand = "z"
            End If
            dblCurrentX = avTokens(lToken + 1): dblCurrentY = avTokens(lToken + 2)
            AddNode adNodes, lNodesCount, peOBJ_SVGPTH_NDETYPE_START, dblCurrentX, dblCurrentY
            bSubPathOpen = True
            dblStartX = dblCurrentX: dblStartY = dblCurrentY
            lToken = lToken + 3
            sLastCommand = "M"

    '-- "m" : a new sub-path, relative to the pen. The previous one, if still open, is closed first,
    '   which counts as a "z". Absolute only as the path's first command, when nothing came before
        Case "m"
            If lToken > lFirstToken + 1 And (LCase(sLastCommand) <> "z" And sLastCommand <> vbNullString) Then
                AddNode adNodes, lNodesCount, peOBJ_SVGPTH_NDETYPE_LINE, dblStartX, dblStartY
                StoreSubPath adNodes, lNodesCount, bSubPathOpen, cSubPaths
                sLastCommand = "z"
            End If
            If sLastCommand = "z" Then
                dblCurrentX = dblCurrentX + avTokens(lToken + 1)
                dblCurrentY = dblCurrentY + avTokens(lToken + 2)
            Else
                dblCurrentX = avTokens(lToken + 1)
                dblCurrentY = avTokens(lToken + 2)
            End If
            AddNode adNodes, lNodesCount, peOBJ_SVGPTH_NDETYPE_START, dblCurrentX, dblCurrentY
            bSubPathOpen = True
            dblStartX = dblCurrentX: dblStartY = dblCurrentY
            lToken = lToken + 3
            sLastCommand = "m"

    '-- the segments : each one a node, its end point made absolute
        Case "L", "l", "C", "c", "H", "h", "V", "v"
            If Not bSubPathOpen Then _
                Err.Raise peERR_ERRHDL_CODENBR_SVGPATHNOSTART, "mxMapsSvgPaths.PathToSubPaths", _
                          "Segment '" & sCommand & "' before any move command"
            Select Case sCommand

            '- a line, to an absolute / a relative point
                Case "L"
                    dblCurrentX = avTokens(lToken + 1): dblCurrentY = avTokens(lToken + 2)
                    AddNode adNodes, lNodesCount, peOBJ_SVGPTH_NDETYPE_LINE, dblCurrentX, dblCurrentY
                    lToken = lToken + 3
                Case "l"
                    dblCurrentX = dblCurrentX + avTokens(lToken + 1): dblCurrentY = dblCurrentY + avTokens(lToken + 2)
                    AddNode adNodes, lNodesCount, peOBJ_SVGPTH_NDETYPE_LINE, dblCurrentX, dblCurrentY
                    lToken = lToken + 3

            '- a curve : the first control point, the second one, the end point ; absolute / relative
                Case "C"
                    AddNode adNodes, lNodesCount, peOBJ_SVGPTH_NDETYPE_CURVE, _
                        avTokens(lToken + 5), avTokens(lToken + 6), _
                        avTokens(lToken + 1), avTokens(lToken + 2), _
                        avTokens(lToken + 3), avTokens(lToken + 4)
                    dblCurrentX = avTokens(lToken + 5): dblCurrentY = avTokens(lToken + 6)
                    lToken = lToken + 7
                Case "c"
                    AddNode adNodes, lNodesCount, peOBJ_SVGPTH_NDETYPE_CURVE, _
                        dblCurrentX + avTokens(lToken + 5), dblCurrentY + avTokens(lToken + 6), _
                        dblCurrentX + avTokens(lToken + 1), dblCurrentY + avTokens(lToken + 2), _
                        dblCurrentX + avTokens(lToken + 3), dblCurrentY + avTokens(lToken + 4)
                    dblCurrentX = dblCurrentX + avTokens(lToken + 5): dblCurrentY = dblCurrentY + avTokens(lToken + 6)
                    lToken = lToken + 7

            '- a horizontal line : x given, y unchanged ; absolute / relative
                Case "H"
                    dblCurrentX = avTokens(lToken + 1)
                    AddNode adNodes, lNodesCount, peOBJ_SVGPTH_NDETYPE_LINE, dblCurrentX, dblCurrentY
                    lToken = lToken + 2
                Case "h"
                    dblCurrentX = dblCurrentX + avTokens(lToken + 1)
                    AddNode adNodes, lNodesCount, peOBJ_SVGPTH_NDETYPE_LINE, dblCurrentX, dblCurrentY
                    lToken = lToken + 2

            '- a vertical line : y given, x unchanged ; absolute / relative
                Case "V"
                    dblCurrentY = avTokens(lToken + 1)
                    AddNode adNodes, lNodesCount, peOBJ_SVGPTH_NDETYPE_LINE, dblCurrentX, dblCurrentY
                    lToken = lToken + 2
                Case "v"
                    dblCurrentY = dblCurrentY + avTokens(lToken + 1)
                    AddNode adNodes, lNodesCount, peOBJ_SVGPTH_NDETYPE_LINE, dblCurrentX, dblCurrentY
                    lToken = lToken + 2

            End Select
            sLastCommand = sCommand

    '-- "z" : the line back onto the start ; the pen goes back there, the sub-path is complete. "Z" is
    '   recorded as "z" too : the moves above only ever compare with the small letter
        Case "z", "Z"
            If Not bSubPathOpen Then _
                Err.Raise peERR_ERRHDL_CODENBR_SVGPATHNOSTART, "mxMapsSvgPaths.PathToSubPaths", _
                          "Closure before any move command"
            AddNode adNodes, lNodesCount, peOBJ_SVGPTH_NDETYPE_LINE, dblStartX, dblStartY
            dblCurrentX = dblStartX: dblCurrentY = dblStartY
            StoreSubPath adNodes, lNodesCount, bSubPathOpen, cSubPaths
            sLastCommand = "z"
            If lToken = lLastToken Then Exit Do Else lToken = lToken + 1

        Case Else
            Err.Raise peERR_ERRHDL_CODENBR_SVGPATHUNKNOWNTOKEN, "mxMapsSvgPaths.PathToSubPaths", _
                      "Unknown path token '" & CStr(vToken) & "'"

        End Select

    '-- The tokens are used up and the last sub-path has no "z" : it is closed all the same
        If lToken > lLastToken Then
            AddNode adNodes, lNodesCount, peOBJ_SVGPTH_NDETYPE_LINE, dblStartX, dblStartY
            StoreSubPath adNodes, lNodesCount, bSubPathOpen, cSubPaths
            Exit Do
        End If
    Loop

    Set PathToSubPaths = cSubPaths

    Exit Function

ErrH:
    Dim lErrN As Long, sErrSrc As String, sErrDesc As String, lErrLine As Long
    lErrN = Err.Number: sErrSrc = Err.Source: sErrDesc = Err.Description: lErrLine = Erl
    '-- Says where in the path : the token's position, and the three tokens on each side of it. Only
    '   reads within the array's bounds : nothing here can fail and hide the error being reported
    If Not fmodArraysFunctions.IsArrayEmpty(avTokens) Then
        Dim lWindowFirst As Long, lWindowLast As Long, lWindowToken As Long, sWindow As String
        lWindowFirst = lToken - 3: If lWindowFirst < LBound(avTokens) Then lWindowFirst = LBound(avTokens)
        lWindowLast = lToken + 3: If lWindowLast > UBound(avTokens) Then lWindowLast = UBound(avTokens)
        For lWindowToken = lWindowFirst To lWindowLast
            sWindow = sWindow & IIf(lWindowToken = lWindowFirst, vbNullString, " ") & CStr(avTokens(lWindowToken))
        Next lWindowToken
        sErrDesc = sErrDesc & " [@ token " & lToken & " : " _
            & IIf(lWindowFirst > LBound(avTokens), "... ", vbNullString) & sWindow _
            & IIf(lWindowLast < UBound(avTokens), " ...", vbNullString) & "]"
    End If
    fmodErrors_RaiseError lErrN, sErrSrc, "mxMapsSvgPaths.PathToSubPaths", sErrDesc, lErrLine

End Function

'----------------------------------------------------------
'-- Purpose       : The anchor point of a sector : the point a data shape is centred on. It is the
'                   centre of gravity of the sector's largest sub-path ; when that centre falls outside
'                   the sub-path, the point inside it that lies farthest from its edges
'-- Prerequisites : cSubPaths comes from Me>PathToSubPaths
'-- Invoked       : mxMapShapesDrawer>DrawFreeForm, at the drawing ; xdevAnchorBench>xdevBenchAnchorShapes,
'                   >xdevBenchAnchorMap
'-- Args          : cSubPaths   - the sector's sub-paths
'                   dblX, dblY  - [out] the anchor point, in SVG coordinates
'                   bIsCentroid - [out, optional] True : the centre of gravity ; False : the fallback
'-- N.B           : - the largest sub-path only, by its area : a sector with islands is anchored on its
'                     mainland, never in the sea between its pieces ;
'                   - everything is computed on the sub-paths' outlines (Me>SubPathOutline) : a curve
'                     counts by points taken on it, since a territory drawn with two curves has no area
'                     when they are read as chords ;
'                   - the centre of gravity of a concave outline - a crescent, a U - may fall outside it.
'                     It is then replaced by the pole of inaccessibility (Me>SubPathPoleOfInaccessibility) ;
'                   - no sub-path with an area raises : there is no anchor to give
'----------------------------------------------------------
Public Sub GetAnchorPoint(ByVal cSubPaths As Collection, ByRef dblX As Double, ByRef dblY As Double, _
                          Optional ByRef bIsCentroid As Boolean)

    On Error GoTo ErrH:

Dim vSubPath        As Variant
Dim adNodes()       As Double
Dim adOutline()     As Double
Dim adLargest()     As Double
Dim dblArea         As Double
Dim dblLargestArea  As Double
Dim dblCentroidX    As Double, dblCentroidY As Double
Dim dblLargestX     As Double, dblLargestY As Double

'---- The largest sub-path, by the area of its outline, and its centre of gravity
    For Each vSubPath In cSubPaths
        adNodes = vSubPath
        adOutline = SubPathOutline(adNodes)
        SubPathAreaCentroid adOutline, dblArea, dblCentroidX, dblCentroidY
        If Abs(dblArea) > dblLargestArea Then
            dblLargestArea = Abs(dblArea)
            adLargest = adOutline
            dblLargestX = dblCentroidX: dblLargestY = dblCentroidY
        End If
    Next vSubPath
    If dblLargestArea = 0 Then _
        Err.Raise peERR_ERRHDL_CODENBR_SVGPATHNOAREA, "mxMapsSvgPaths.GetAnchorPoint", _
                  "No sub-path with an area : the sector has no anchor point"

'---- Inside its sub-path : the centre of gravity. Outside (a concave outline) : the pole of inaccessibility
    If IsPointInSubPath(adLargest, dblLargestX, dblLargestY) Then
        dblX = dblLargestX: dblY = dblLargestY
        bIsCentroid = True
    Else
        SubPathPoleOfInaccessibility adLargest, dblLargestArea, dblX, dblY
        bIsCentroid = False
    End If

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsSvgPaths.GetAnchorPoint", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : The sub-paths worth drawing : those whose larger side reaches a minimum size,
'                   plus the largest one in any case
'-- Prerequisites : cSubPaths comes from Me>PathToSubPaths
'-- Invoked       : mxMapShapesDrawer>DrawFreeForm
'-- Args          : cSubPaths - the sector's sub-paths
'                   dblMinSize - the minimum larger side, in SVG coordinates
'-- Returns       : the sub-paths kept, in their order
'-- N.B           : the size is the box of the points the nodes reach : a curve's control points do not
'                   widen it. The largest sub-path is kept even under the minimum, so that no sector is
'                   left without a shape
'----------------------------------------------------------
Public Function DropTinySubPaths(ByVal cSubPaths As Collection, ByVal dblMinSize As Double) As Collection

    On Error GoTo ErrH:

Dim cKept       As Collection
Dim vSubPath    As Variant
Dim adNodes()   As Double
Dim adSide()    As Double
Dim dblMinX     As Double, dblMaxX As Double
Dim dblMinY     As Double, dblMaxY As Double
Dim dblLargest  As Double
Dim lLargest    As Long
Dim i           As Long
Dim j           As Long

    If cSubPaths.Count = 0 Then
        Set DropTinySubPaths = cSubPaths
        Exit Function
    End If

'---- The larger side of each sub-path, and the largest sub-path
    ReDim adSide(1 To cSubPaths.Count)
    For Each vSubPath In cSubPaths
        i = i + 1
        adNodes = vSubPath
        dblMinX = adNodes(peOBJ_SVGPTH_NODEROW_X, 0)
        dblMaxX = dblMinX
        dblMinY = adNodes(peOBJ_SVGPTH_NODEROW_Y, 0)
        dblMaxY = dblMinY
        For j = 1 To UBound(adNodes, 2)
            If adNodes(peOBJ_SVGPTH_NODEROW_X, j) < dblMinX Then dblMinX = adNodes(peOBJ_SVGPTH_NODEROW_X, j)
            If adNodes(peOBJ_SVGPTH_NODEROW_X, j) > dblMaxX Then dblMaxX = adNodes(peOBJ_SVGPTH_NODEROW_X, j)
            If adNodes(peOBJ_SVGPTH_NODEROW_Y, j) < dblMinY Then dblMinY = adNodes(peOBJ_SVGPTH_NODEROW_Y, j)
            If adNodes(peOBJ_SVGPTH_NODEROW_Y, j) > dblMaxY Then dblMaxY = adNodes(peOBJ_SVGPTH_NODEROW_Y, j)
        Next j
        adSide(i) = dblMaxX - dblMinX
        If dblMaxY - dblMinY > adSide(i) Then adSide(i) = dblMaxY - dblMinY
        If adSide(i) > dblLargest Or lLargest = 0 Then
            dblLargest = adSide(i)
            lLargest = i
        End If
    Next vSubPath

'---- The sub-paths kept
    Set cKept = New Collection
    i = 0
    For Each vSubPath In cSubPaths
        i = i + 1
        If adSide(i) >= dblMinSize Or i = lLargest Then cKept.Add vSubPath
    Next vSubPath

    Set DropTinySubPaths = cKept

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsSvgPaths.DropTinySubPaths", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : The sub-paths worth drawing : those that do not lie inside a larger sub-path of the
'                   same path, plus the largest one in any case
'-- Prerequisites : cSubPaths comes from Me>PathToSubPaths
'-- Invoked       : mxMapShapesDrawer>DrawFreeForm
'-- Args          : cSubPaths - the path's sub-paths
'-- Returns       : the sub-paths kept, in their order
'-- N.B           : a sub-path lies inside another when the centre of its box does. A real island lies
'                   outside the land it goes with ; a piece inside it is a sliver laid on the land, or a
'                   hole, which a freeform draws filled : only its outline shows. An island in a lake that
'                   is a hole of the land is dropped too
'-- N.B           : the box test comes first, against the larger sub-paths only ; an outline is computed
'                   once, when a box first holds a centre. No size is involved : the test needs no scale
'----------------------------------------------------------
Public Function DropContainedSubPaths(ByVal cSubPaths As Collection) As Collection

    On Error GoTo ErrH:

Dim cKept           As Collection
Dim vSubPath        As Variant
Dim adNodes()       As Double
Dim adOutline()     As Double
Dim avNodes()       As Variant
Dim avOutline()     As Variant
Dim adMinX()        As Double, adMaxX() As Double
Dim adMinY()        As Double, adMaxY() As Double
Dim adSide()        As Double
Dim abDropped()     As Boolean
Dim dblCentreX      As Double, dblCentreY As Double
Dim lCount          As Long
Dim lLargest        As Long
Dim i               As Long
Dim j               As Long
Dim k               As Long

    lCount = cSubPaths.Count
    If lCount <= 1 Then
        Set DropContainedSubPaths = cSubPaths
        Exit Function
    End If

'---- Each sub-path's box and larger side, and the largest sub-path
    ReDim avNodes(1 To lCount)
    ReDim avOutline(1 To lCount)
    ReDim adMinX(1 To lCount)
    ReDim adMaxX(1 To lCount)
    ReDim adMinY(1 To lCount)
    ReDim adMaxY(1 To lCount)
    ReDim adSide(1 To lCount)
    ReDim abDropped(1 To lCount)
    For Each vSubPath In cSubPaths
        i = i + 1
        avNodes(i) = vSubPath
        adNodes = vSubPath
        adMinX(i) = adNodes(peOBJ_SVGPTH_NODEROW_X, 0)
        adMaxX(i) = adMinX(i)
        adMinY(i) = adNodes(peOBJ_SVGPTH_NODEROW_Y, 0)
        adMaxY(i) = adMinY(i)
        For k = 1 To UBound(adNodes, 2)
            If adNodes(peOBJ_SVGPTH_NODEROW_X, k) < adMinX(i) Then adMinX(i) = adNodes(peOBJ_SVGPTH_NODEROW_X, k)
            If adNodes(peOBJ_SVGPTH_NODEROW_X, k) > adMaxX(i) Then adMaxX(i) = adNodes(peOBJ_SVGPTH_NODEROW_X, k)
            If adNodes(peOBJ_SVGPTH_NODEROW_Y, k) < adMinY(i) Then adMinY(i) = adNodes(peOBJ_SVGPTH_NODEROW_Y, k)
            If adNodes(peOBJ_SVGPTH_NODEROW_Y, k) > adMaxY(i) Then adMaxY(i) = adNodes(peOBJ_SVGPTH_NODEROW_Y, k)
        Next k
        adSide(i) = adMaxX(i) - adMinX(i)
        If adMaxY(i) - adMinY(i) > adSide(i) Then adSide(i) = adMaxY(i) - adMinY(i)
        If lLargest = 0 Then
            lLargest = i
        ElseIf adSide(i) > adSide(lLargest) Then
            lLargest = i
        End If
    Next vSubPath

'---- A sub-path whose box centre lies inside a larger sub-path is not drawn
    For i = 1 To lCount
        If i <> lLargest Then
            dblCentreX = (adMinX(i) + adMaxX(i)) / 2
            dblCentreY = (adMinY(i) + adMaxY(i)) / 2
            For j = 1 To lCount
                If j <> i And adSide(j) > adSide(i) Then
                    If dblCentreX > adMinX(j) And dblCentreX < adMaxX(j) And _
                       dblCentreY > adMinY(j) And dblCentreY < adMaxY(j) Then
                        If IsEmpty(avOutline(j)) Then
                            adNodes = avNodes(j)
                            avOutline(j) = SubPathOutline(adNodes)
                        End If
                        adOutline = avOutline(j)
                        If IsPointInSubPath(adOutline, dblCentreX, dblCentreY) Then
                            abDropped(i) = True
                            Exit For
                        End If
                    End If
                End If
            Next j
        End If
    Next i

'---- The sub-paths kept
    Set cKept = New Collection
    i = 0
    For Each vSubPath In cSubPaths
        i = i + 1
        If Not abDropped(i) Then cKept.Add vSubPath
    Next vSubPath

    Set DropContainedSubPaths = cKept

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsSvgPaths.DropContainedSubPaths", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Appends one node - one column - to the sub-path being built
'-- Prerequisites : none : the array is created on the sub-path's first node
'-- Invoked       : Me>PathToSubPaths
'-- Args          : adNodes      - the sub-path being built (row, node)
'                   lNodesCount  - its nodes so far ; incremented
'                   eType        - the node's type
'                   dblX, dblY   - the point the node reaches
'                   dblCtrl1X .. dblCtrl2Y - a curve's two control points ; 0 for a start or a line
'-- N.B           : the array is created with room for clSVGPATH_INITIALCAPACITY nodes, and its room
'                   doubles each time it is full : a few ReDim Preserve per sub-path, not one per node.
'                   Me>StoreSubPath cuts it down to the nodes actually added
'----------------------------------------------------------
Private Sub AddNode(ByRef adNodes() As Double, ByRef lNodesCount As Long, _
                    ByVal eType As peOBJ_SVGPTH_NDETYPES, ByVal dblX As Double, ByVal dblY As Double, _
                    Optional ByVal dblCtrl1X As Double, Optional ByVal dblCtrl1Y As Double, _
                    Optional ByVal dblCtrl2X As Double, Optional ByVal dblCtrl2Y As Double)

    On Error GoTo ErrH:

    If lNodesCount = 0 Then
        ReDim adNodes(peOBJ_SVGPTH_NODEROW_TYPE To peOBJ_SVGPTH_NODEROW_CTRL2Y, _
                      0 To clSVGPATH_INITIALCAPACITY - 1)
    ElseIf lNodesCount > UBound(adNodes, 2) Then
        ReDim Preserve adNodes(peOBJ_SVGPTH_NODEROW_TYPE To peOBJ_SVGPTH_NODEROW_CTRL2Y, _
                               0 To 2 * (UBound(adNodes, 2) + 1) - 1)
    End If
    adNodes(peOBJ_SVGPTH_NODEROW_TYPE, lNodesCount) = eType
    adNodes(peOBJ_SVGPTH_NODEROW_X, lNodesCount) = dblX
    adNodes(peOBJ_SVGPTH_NODEROW_Y, lNodesCount) = dblY
    adNodes(peOBJ_SVGPTH_NODEROW_CTRL1X, lNodesCount) = dblCtrl1X
    adNodes(peOBJ_SVGPTH_NODEROW_CTRL1Y, lNodesCount) = dblCtrl1Y
    adNodes(peOBJ_SVGPTH_NODEROW_CTRL2X, lNodesCount) = dblCtrl2X
    adNodes(peOBJ_SVGPTH_NODEROW_CTRL2Y, lNodesCount) = dblCtrl2Y
    lNodesCount = lNodesCount + 1

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsSvgPaths.AddNode", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : The sub-path being built is complete : stores it and starts afresh
'-- Prerequisites : none : with no node added, there is nothing to store
'-- Invoked       : Me>PathToSubPaths
'-- Args          : adNodes      - the sub-path being built ; emptied
'                   lNodesCount  - its nodes ; reset to 0
'                   bSubPathOpen - whether a sub-path is being built ; reset to False
'                   cSubPaths    - the sub-paths stored so far ; the new one is added last
'-- N.B           : the array is cut down to its nodes, then added to the collection. Adding an array to
'                   a Collection stores a copy of it : emptying adNodes afterwards leaves the stored one
'                   untouched
'----------------------------------------------------------
Private Sub StoreSubPath(ByRef adNodes() As Double, ByRef lNodesCount As Long, ByRef bSubPathOpen As Boolean, _
                         ByVal cSubPaths As Collection)

    On Error GoTo ErrH:

    If lNodesCount = 0 Then bSubPathOpen = False: Exit Sub
    ReDim Preserve adNodes(peOBJ_SVGPTH_NODEROW_TYPE To peOBJ_SVGPTH_NODEROW_CTRL2Y, 0 To lNodesCount - 1)
    cSubPaths.Add adNodes
    Erase adNodes
    lNodesCount = 0
    bSubPathOpen = False

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsSvgPaths.StoreSubPath", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : The outline of a sub-path : the polygon it really draws, each curve replaced by points
'                   taken on it
'-- Prerequisites : adNodes is a sub-path (Me>PathToSubPaths) : its node 0 is the start, never a curve
'-- Invoked       : Me>DropContainedSubPaths, >GetAnchorPoint
'-- Args          : adNodes - the sub-path
'-- Returns       : a Double array (row, point) : rows peOBJ_SVGPTH_NODEROW_X and _Y only, one column per
'                   point - the computations on the outline read it as they would read the nodes
'-- N.B           : a start or a line gives the point it reaches. A curve gives 7 points on it, then the
'                   point it reaches : a cubic Bezier curve from P0 (the previous node's point) to P3,
'                   bent by C1 and C2, passes at t (0 to 1) through
'                       B(t) = (1-t)^3 P0 + 3 (1-t)^2 t C1 + 3 (1-t) t^2 C2 + t^3 P3
'                   taken here at t = 1/8, 2/8 .. 7/8. 8 segments per curve give a circle 97 % of its area
'                   and its exact centre
'----------------------------------------------------------
Private Function SubPathOutline(ByRef adNodes() As Double) As Double()

    On Error GoTo ErrH:

Const lCURVE_SEGMENTS   As Long = 8
Dim adOutline()         As Double
Dim lNode               As Long
Dim lPoint              As Long
Dim lStep               As Long
Dim dblT                As Double, dblU As Double
Dim dblStartX           As Double, dblStartY As Double

'---- The points count : one per node, lCURVE_SEGMENTS per curve
    For lNode = 0 To UBound(adNodes, 2)
        If adNodes(peOBJ_SVGPTH_NODEROW_TYPE, lNode) = peOBJ_SVGPTH_NDETYPE_CURVE Then
            lPoint = lPoint + lCURVE_SEGMENTS
        Else
            lPoint = lPoint + 1
        End If
    Next lNode
    ReDim adOutline(peOBJ_SVGPTH_NODEROW_X To peOBJ_SVGPTH_NODEROW_Y, 0 To lPoint - 1)

'---- The points : a curve's intermediate ones first, then the point each node reaches
    lPoint = 0
    For lNode = 0 To UBound(adNodes, 2)
        If adNodes(peOBJ_SVGPTH_NODEROW_TYPE, lNode) = peOBJ_SVGPTH_NDETYPE_CURVE Then
            dblStartX = adNodes(peOBJ_SVGPTH_NODEROW_X, lNode - 1)
            dblStartY = adNodes(peOBJ_SVGPTH_NODEROW_Y, lNode - 1)
            For lStep = 1 To lCURVE_SEGMENTS - 1
                dblT = lStep / lCURVE_SEGMENTS: dblU = 1 - dblT
                adOutline(peOBJ_SVGPTH_NODEROW_X, lPoint) = dblU * dblU * dblU * dblStartX _
                    + 3 * dblU * dblU * dblT * adNodes(peOBJ_SVGPTH_NODEROW_CTRL1X, lNode) _
                    + 3 * dblU * dblT * dblT * adNodes(peOBJ_SVGPTH_NODEROW_CTRL2X, lNode) _
                    + dblT * dblT * dblT * adNodes(peOBJ_SVGPTH_NODEROW_X, lNode)
                adOutline(peOBJ_SVGPTH_NODEROW_Y, lPoint) = dblU * dblU * dblU * dblStartY _
                    + 3 * dblU * dblU * dblT * adNodes(peOBJ_SVGPTH_NODEROW_CTRL1Y, lNode) _
                    + 3 * dblU * dblT * dblT * adNodes(peOBJ_SVGPTH_NODEROW_CTRL2Y, lNode) _
                    + dblT * dblT * dblT * adNodes(peOBJ_SVGPTH_NODEROW_Y, lNode)
                lPoint = lPoint + 1
            Next lStep
        End If
        adOutline(peOBJ_SVGPTH_NODEROW_X, lPoint) = adNodes(peOBJ_SVGPTH_NODEROW_X, lNode)
        adOutline(peOBJ_SVGPTH_NODEROW_Y, lPoint) = adNodes(peOBJ_SVGPTH_NODEROW_Y, lNode)
        lPoint = lPoint + 1
    Next lNode

    SubPathOutline = adOutline

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsSvgPaths.SubPathOutline", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : The area of a sub-path and its centre of gravity
'-- Prerequisites : adOutline is a sub-path's outline (Me>SubPathOutline)
'-- Invoked       : Me>GetAnchorPoint
'-- Args          : adOutline            - the sub-path's outline
'                   dblArea            - [out] its area, signed : the sign says the direction it turns in
'                   dblCentroidX, ..Y  - [out] its centre of gravity ; its start when the area is 0
'-- N.B           : the shoelace formula : each edge, from a point to the next one (the last back to the
'                   first), adds the cross product of its two ends ; their sum is twice the area, and the
'                   same products, weighted by the edges' middles, give the centre. The points are taken
'                   relative to the start, which keeps the precision on large coordinates
'----------------------------------------------------------
Private Sub SubPathAreaCentroid(ByRef adOutline() As Double, ByRef dblArea As Double, _
                                ByRef dblCentroidX As Double, ByRef dblCentroidY As Double)

    On Error GoTo ErrH:

Dim lNode           As Long
Dim lNext           As Long
Dim lLastNode       As Long
Dim dblOriginX      As Double, dblOriginY As Double
Dim dblX1           As Double, dblY1 As Double
Dim dblX2           As Double, dblY2 As Double
Dim dblCross        As Double
Dim dblTwiceArea    As Double
Dim dblSumX         As Double, dblSumY As Double

    lLastNode = UBound(adOutline, 2)
    dblOriginX = adOutline(peOBJ_SVGPTH_NODEROW_X, 0): dblOriginY = adOutline(peOBJ_SVGPTH_NODEROW_Y, 0)
    For lNode = 0 To lLastNode
        If lNode = lLastNode Then lNext = 0 Else lNext = lNode + 1
        dblX1 = adOutline(peOBJ_SVGPTH_NODEROW_X, lNode) - dblOriginX
        dblY1 = adOutline(peOBJ_SVGPTH_NODEROW_Y, lNode) - dblOriginY
        dblX2 = adOutline(peOBJ_SVGPTH_NODEROW_X, lNext) - dblOriginX
        dblY2 = adOutline(peOBJ_SVGPTH_NODEROW_Y, lNext) - dblOriginY
        dblCross = dblX1 * dblY2 - dblX2 * dblY1
        dblTwiceArea = dblTwiceArea + dblCross
        dblSumX = dblSumX + (dblX1 + dblX2) * dblCross
        dblSumY = dblSumY + (dblY1 + dblY2) * dblCross
    Next lNode

    dblArea = dblTwiceArea / 2
    If dblTwiceArea <> 0 Then
        dblCentroidX = dblOriginX + dblSumX / (3 * dblTwiceArea)
        dblCentroidY = dblOriginY + dblSumY / (3 * dblTwiceArea)
    Else
        dblCentroidX = dblOriginX: dblCentroidY = dblOriginY
    End If

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsSvgPaths.SubPathAreaCentroid", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Whether a point lies inside a sub-path
'-- Prerequisites : adOutline is a sub-path's outline (Me>SubPathOutline)
'-- Invoked       : Me>DropContainedSubPaths, >GetAnchorPoint, >SubPathSignedDistance
'-- Args          : adOutline    - the sub-path's outline
'                   dblX, dblY - the point
'-- Returns       : True when inside
'-- N.B           : the ray test : a half-line drawn from the point towards the right crosses the outline
'                   an odd number of times when the point is inside, an even number when outside. Each
'                   edge that straddles the point's height is crossed if it lies to the point's right
'----------------------------------------------------------
Private Function IsPointInSubPath(ByRef adOutline() As Double, ByVal dblX As Double, ByVal dblY As Double) As Boolean

    On Error GoTo ErrH:

Dim lNode           As Long
Dim lPrevious       As Long
Dim dblX1           As Double, dblY1 As Double
Dim dblX2           As Double, dblY2 As Double
Dim bInside         As Boolean

    lPrevious = UBound(adOutline, 2)
    For lNode = 0 To UBound(adOutline, 2)
        dblX1 = adOutline(peOBJ_SVGPTH_NODEROW_X, lNode): dblY1 = adOutline(peOBJ_SVGPTH_NODEROW_Y, lNode)
        dblX2 = adOutline(peOBJ_SVGPTH_NODEROW_X, lPrevious): dblY2 = adOutline(peOBJ_SVGPTH_NODEROW_Y, lPrevious)
        '-- the edge straddles the point's height (never true for a horizontal edge : no division by 0)
        If (dblY1 > dblY) <> (dblY2 > dblY) Then
            If dblX < (dblX2 - dblX1) * (dblY - dblY1) / (dblY2 - dblY1) + dblX1 Then bInside = Not bInside
        End If
        lPrevious = lNode
    Next lNode

    IsPointInSubPath = bInside

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsSvgPaths.IsPointInSubPath", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : The distance from a point to a sub-path's outline : positive inside, negative outside
'-- Prerequisites : adOutline is a sub-path's outline (Me>SubPathOutline)
'-- Invoked       : Me>SubPathPoleOfInaccessibility
'-- Args          : adOutline    - the sub-path's outline
'                   dblX, dblY - the point
'-- Returns       : the signed distance
'-- N.B           : the shortest distance to each edge : the point is projected onto the edge's line,
'                   and the projection held within the edge's two ends
'----------------------------------------------------------
Private Function SubPathSignedDistance(ByRef adOutline() As Double, ByVal dblX As Double, ByVal dblY As Double) As Double

    On Error GoTo ErrH:

Dim lNode           As Long
Dim lPrevious       As Long
Dim dblX1           As Double, dblY1 As Double
Dim dblEdgeX        As Double, dblEdgeY As Double
Dim dblRatio        As Double
Dim dblNearX        As Double, dblNearY As Double
Dim dblSquare       As Double
Dim dblMinSquare    As Double

    dblMinSquare = 1E+308
    lPrevious = UBound(adOutline, 2)
    For lNode = 0 To UBound(adOutline, 2)
        dblX1 = adOutline(peOBJ_SVGPTH_NODEROW_X, lPrevious): dblY1 = adOutline(peOBJ_SVGPTH_NODEROW_Y, lPrevious)
        dblEdgeX = adOutline(peOBJ_SVGPTH_NODEROW_X, lNode) - dblX1
        dblEdgeY = adOutline(peOBJ_SVGPTH_NODEROW_Y, lNode) - dblY1
        '-- where the point falls along the edge : 0 at its start, 1 at its end, held in between
        dblNearX = dblX1: dblNearY = dblY1
        If dblEdgeX <> 0 Or dblEdgeY <> 0 Then
            dblRatio = ((dblX - dblX1) * dblEdgeX + (dblY - dblY1) * dblEdgeY) / (dblEdgeX * dblEdgeX + dblEdgeY * dblEdgeY)
            If dblRatio > 1 Then dblRatio = 1
            If dblRatio > 0 Then dblNearX = dblX1 + dblRatio * dblEdgeX: dblNearY = dblY1 + dblRatio * dblEdgeY
        End If
        dblSquare = (dblX - dblNearX) * (dblX - dblNearX) + (dblY - dblNearY) * (dblY - dblNearY)
        If dblSquare < dblMinSquare Then dblMinSquare = dblSquare
        lPrevious = lNode
    Next lNode

    SubPathSignedDistance = Sqr(dblMinSquare)
    If Not IsPointInSubPath(adOutline, dblX, dblY) Then SubPathSignedDistance = -SubPathSignedDistance

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsSvgPaths.SubPathSignedDistance", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : The pole of inaccessibility of a sub-path : the point inside it that lies farthest
'                   from its outline - the centre of the largest circle that fits in it
'-- Prerequisites : adOutline is the outline of a sub-path with an area (Me>GetAnchorPoint)
'-- Invoked       : Me>GetAnchorPoint, when the centre of gravity falls outside
'-- Args          : adOutline    - the sub-path's outline
'                   dblArea    - its area, unsigned
'                   dblX, dblY - [out] the pole
'-- N.B           : the "polylabel" method (Mapbox). The sub-path's box is covered with square cells. No
'                   point of a cell can be farther from the outline than its centre's distance plus the
'                   half-diagonal : its potential. The most promising cell is taken first ; it is split
'                   into 4 while its potential exceeds the best distance by more than the precision, a
'                   twentieth of the outline's typical width
'-- N.B           : the waiting cells are held in an array (row, cell), its rows named by
'                   ceARR_SVGPTH_ROW_POLECELL, and searched by a plain scan : a few hundred cells at most.
'                   A best point still outside at the end raises
'----------------------------------------------------------
Private Sub SubPathPoleOfInaccessibility(ByRef adOutline() As Double, ByVal dblArea As Double, _
                                         ByRef dblX As Double, ByRef dblY As Double)

    On Error GoTo ErrH:

Dim adCells()           As Double
Dim lCellsCount         As Long
Dim lNode               As Long
Dim lCell               As Long
Dim lBestCell           As Long
Dim dblMinX             As Double, dblMinY As Double
Dim dblMaxX             As Double, dblMaxY As Double
Dim dblPerimeter        As Double
Dim dblPrecision        As Double
Dim dblCellSize         As Double
Dim dblHalf             As Double
Dim dblCellX            As Double, dblCellY As Double
Dim dblBestX            As Double, dblBestY As Double, dblBestDistance As Double
Dim dblDistance         As Double
Dim dblQuarter          As Double
Dim i                   As Long

'---- The box and the perimeter
    dblMinX = 1E+308: dblMinY = 1E+308: dblMaxX = -1E+308: dblMaxY = -1E+308
    For lNode = 0 To UBound(adOutline, 2)
        dblCellX = adOutline(peOBJ_SVGPTH_NODEROW_X, lNode): dblCellY = adOutline(peOBJ_SVGPTH_NODEROW_Y, lNode)
        If dblCellX < dblMinX Then dblMinX = dblCellX
        If dblCellX > dblMaxX Then dblMaxX = dblCellX
        If dblCellY < dblMinY Then dblMinY = dblCellY
        If dblCellY > dblMaxY Then dblMaxY = dblCellY
        If lNode > 0 Then dblPerimeter = dblPerimeter + _
            Sqr((dblCellX - adOutline(peOBJ_SVGPTH_NODEROW_X, lNode - 1)) ^ 2 + _
                (dblCellY - adOutline(peOBJ_SVGPTH_NODEROW_Y, lNode - 1)) ^ 2)
    Next lNode
    dblPrecision = dblArea / dblPerimeter / 10

'---- The first best guess : the box's centre
    dblBestX = (dblMinX + dblMaxX) / 2: dblBestY = (dblMinY + dblMaxY) / 2
    dblBestDistance = SubPathSignedDistance(adOutline, dblBestX, dblBestY)

'---- The box covered with square cells, as large as its smaller side
    dblCellSize = dblMaxX - dblMinX
    If dblMaxY - dblMinY < dblCellSize Then dblCellSize = dblMaxY - dblMinY
    dblHalf = dblCellSize / 2
    lCellsCount = 0
    ReDim adCells(ceARR_SVGPTH_ROW_POLECELL_X To ceARR_SVGPTH_ROW_POLECELL_POTENTIAL, 0 To 63)
    dblCellX = dblMinX
    Do While dblCellX < dblMaxX
        dblCellY = dblMinY
        Do While dblCellY < dblMaxY
            AddPoleCell adCells, lCellsCount, adOutline, dblCellX + dblHalf, dblCellY + dblHalf, dblHalf
            dblCellY = dblCellY + dblCellSize
        Loop
        dblCellX = dblCellX + dblCellSize
    Loop

'---- The most promising cell first, until none can beat the best point by more than the precision
    Do While lCellsCount > 0
        lBestCell = 0
        For lCell = 1 To lCellsCount - 1
            If adCells(ceARR_SVGPTH_ROW_POLECELL_POTENTIAL, lCell) > adCells(ceARR_SVGPTH_ROW_POLECELL_POTENTIAL, lBestCell) Then lBestCell = lCell
        Next lCell
        dblCellX = adCells(ceARR_SVGPTH_ROW_POLECELL_X, lBestCell): dblCellY = adCells(ceARR_SVGPTH_ROW_POLECELL_Y, lBestCell)
        dblHalf = adCells(ceARR_SVGPTH_ROW_POLECELL_HALF, lBestCell)
        dblDistance = adCells(ceARR_SVGPTH_ROW_POLECELL_DISTANCE, lBestCell)
        '-- taken out : the last cell moves into its place
        lCellsCount = lCellsCount - 1
        For i = ceARR_SVGPTH_ROW_POLECELL_X To ceARR_SVGPTH_ROW_POLECELL_POTENTIAL
            adCells(i, lBestCell) = adCells(i, lCellsCount)
        Next i
        '-- a better point ?
        If dblDistance > dblBestDistance Then
            dblBestX = dblCellX: dblBestY = dblCellY: dblBestDistance = dblDistance
        End If
        '-- worth splitting : its 4 quarters
        If dblDistance + dblHalf * Sqr(2) - dblBestDistance > dblPrecision Then
            dblQuarter = dblHalf / 2
            AddPoleCell adCells, lCellsCount, adOutline, dblCellX - dblQuarter, dblCellY - dblQuarter, dblQuarter
            AddPoleCell adCells, lCellsCount, adOutline, dblCellX + dblQuarter, dblCellY - dblQuarter, dblQuarter
            AddPoleCell adCells, lCellsCount, adOutline, dblCellX - dblQuarter, dblCellY + dblQuarter, dblQuarter
            AddPoleCell adCells, lCellsCount, adOutline, dblCellX + dblQuarter, dblCellY + dblQuarter, dblQuarter
        End If
    Loop

    If dblBestDistance <= 0 Then _
        Err.Raise peERR_ERRHDL_CODENBR_UNEXPECTEDACTION, "mxMapsSvgPaths.SubPathPoleOfInaccessibility", _
                  "No point found inside the sub-path (best distance " & dblBestDistance & ")"
    dblX = dblBestX: dblY = dblBestY

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsSvgPaths.SubPathPoleOfInaccessibility", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Adds one cell to the cells waiting in Me>SubPathPoleOfInaccessibility
'-- Prerequisites : adCells is dimensioned (rows ceARR_SVGPTH_ROW_POLECELL)
'-- Invoked       : Me>SubPathPoleOfInaccessibility
'-- Args          : adCells     - the cells waiting (row, cell) ; grown when full
'                   lCellsCount - their count ; incremented
'                   adOutline     - the sub-path's outline
'                   dblX, dblY  - the cell's centre
'                   dblHalf     - its half side
'-- N.B           : the potential is the centre's distance plus the half-diagonal : no point of the
'                   cell can lie farther from the outline than that
'----------------------------------------------------------
Private Sub AddPoleCell(ByRef adCells() As Double, ByRef lCellsCount As Long, ByRef adOutline() As Double, _
                        ByVal dblX As Double, ByVal dblY As Double, ByVal dblHalf As Double)

    On Error GoTo ErrH:

Dim dblDistance As Double

    If lCellsCount > UBound(adCells, 2) Then _
        ReDim Preserve adCells(ceARR_SVGPTH_ROW_POLECELL_X To ceARR_SVGPTH_ROW_POLECELL_POTENTIAL, _
                               0 To 2 * (UBound(adCells, 2) + 1) - 1)
    dblDistance = SubPathSignedDistance(adOutline, dblX, dblY)
    adCells(ceARR_SVGPTH_ROW_POLECELL_X, lCellsCount) = dblX
    adCells(ceARR_SVGPTH_ROW_POLECELL_Y, lCellsCount) = dblY
    adCells(ceARR_SVGPTH_ROW_POLECELL_HALF, lCellsCount) = dblHalf
    adCells(ceARR_SVGPTH_ROW_POLECELL_DISTANCE, lCellsCount) = dblDistance
    adCells(ceARR_SVGPTH_ROW_POLECELL_POTENTIAL, lCellsCount) = dblDistance + dblHalf * Sqr(2)
    lCellsCount = lCellsCount + 1

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapsSvgPaths.AddPoleCell", Err.Description, Erl

End Sub
