VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "mxMapLayout"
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
' Class name    : mxMapLayout
' Hierarchy     : ThisWorkbook > mxMaps > mxMap > mxMapLayout
' Purpose       : Handles the map sheet page layout : paper size, orientation, legend
'                 zone position, print area and print settings
' Depends on    : mxMap, mxMapIDsHandler, mxMapBackupSheet, mxMapsPaperFormats,
'                 mxBackgroundShapes, mxLegendShapes
'
'------------------------------------------------------------------------------


'--------------------------------------
' Properties
'--------------------------------------
' Parent                                mxMap                               Read-Write  : write-once
' ParentMap                             mxMap                               Read-Write  : also wires MapIDsHandler
' MapIDsHandler                         mxMapIDsHandler                     Read-Only   : set through ParentMap
' DefaultPaperSize                      String                              Read-Write  : XlPaperSize value, from the source settings
' DefaultOrientation                    String                              Read-Write  : XlPageOrientation value, from the source
' PaperSize                             String                              Read-Write  : Let also applies to the sheet PageSetup
' Orientation                           String                              Read-Write  : Let also applies to the sheet PageSetup
' LegendZonePosition                    peOBJ_LGDSHP_ZNPOSTNS               Read-Write  : Let triggers the legends re-layout
'--------------------------------------

'--------------------------------------
' Methods
'--------------------------------------
' Public  InitMapLayout                 ()                                              : defaults from the source, applied to sheet
' Public  SetLegendZonePositionNoRelayout _
'                                       (ByVal eZone As peOBJ_LGDSHP_ZNPOSTNS)          : sets the field without re-layout
' Public  SaveSettingsMapLayout         ()                                              : relays to the backup sheet save
' Public  SetPrintArea                  ()                                              : print area over map + legend zone
' Private ContentBottomRightCell        (ByVal oSheet As Worksheet) As Range            : bottom-right cell of the drawn content
' Public  SetPrintSettings              ()                                              : ready-to-print PageSetup configuration
'--------------------------------------


Option Explicit

'----- Class properties variables
Private cpParent                        As mxMap
Private cpParentMap                     As mxMap
Private cpMapIDsHandler                 As mxMapIDsHandler
Private cpDefaultPaperSize              As String
Private cpDefaultOrientation            As String
Private cpPaperSize                     As String
Private cpOrientation                   As String
Private cpLegendZonePosition            As peOBJ_LGDSHP_ZNPOSTNS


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

''''''''''''''
' DefaultPaperSize
''''''''''''''
Public Property Let DefaultPaperSize(ByVal NewDefaultPaperSize As String)
      cpDefaultPaperSize = NewDefaultPaperSize
End Property

Public Property Get DefaultPaperSize() As String
    DefaultPaperSize = cpDefaultPaperSize
End Property

''''''''''''''
' DefaultOrientation
''''''''''''''
Public Property Let DefaultOrientation(ByVal NewDefaultOrientation As String)
      cpDefaultOrientation = NewDefaultOrientation
End Property

Public Property Get DefaultOrientation() As String
    DefaultOrientation = cpDefaultOrientation
End Property

''''''''''''''
' PaperSize
''''''''''''''
Public Property Let PaperSize(ByVal NewPaperSize As String)
      cpPaperSize = NewPaperSize
      Me.Parent.MapSheet.PageSetup.PaperSize = CLng(NewPaperSize)
End Property

Public Property Get PaperSize() As String
    PaperSize = cpPaperSize
End Property

''''''''''''''
' Orientation
''''''''''''''
Public Property Let Orientation(ByVal NewOrientation As String)
      cpOrientation = NewOrientation
      Me.Parent.MapSheet.PageSetup.Orientation = CLng(NewOrientation)
End Property

Public Property Get Orientation() As String
    Orientation = cpOrientation
End Property

''''''''''''''
' LegendZonePosition
''''''''''''''
Public Property Let LegendZonePosition(ByVal eZone As peOBJ_LGDSHP_ZNPOSTNS)
    cpLegendZonePosition = eZone
    Me.ParentMap.LegendShapes.OnZonePositionChanged
End Property

Public Property Get LegendZonePosition() As peOBJ_LGDSHP_ZNPOSTNS
    LegendZonePosition = cpLegendZonePosition
End Property


'----------------------------------------------------------
' Methods
'----------------------------------------------------------


'----------------------------------------------------------
'-- Purpose       : Reads the layout defaults from the map source settings and applies them
'                   (the PaperSize and Orientation Lets also write the sheet PageSetup)
'-- Prerequisites : Me>Parent>MapSourceSheet is bound
'-- Invoked       : mxMap>DrawMap
'-- Args          : none
'----------------------------------------------------------
Public Sub InitMapLayout()

    On Error GoTo ErrH:

    With Me
        With .Parent.MapSourceSheet
            Me.DefaultPaperSize = .GetSettingsDefaultPaperFormat
            Me.DefaultOrientation = .GetSettingsDefaultOrientation
        End With
        .PaperSize = .DefaultPaperSize
        .Orientation = .DefaultOrientation
    End With
    
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapLayout.InitMapLayout", Err.Description, Erl
    
End Sub

'----------------------------------------------------------
'-- Purpose       : Sets the legend zone position field without firing OnZonePositionChanged :
'                   used by the overflow fallback in Layout (placement already done) to
'                   avoid a re-entrant re-layout
'-- Prerequisites : none
'-- Invoked       : mxLegendShapes>Layout
'-- Args          : eZone = the zone position to store
'----------------------------------------------------------
Public Sub SetLegendZonePositionNoRelayout(ByVal eZone As peOBJ_LGDSHP_ZNPOSTNS)

    On Error GoTo ErrH:

    cpLegendZonePosition = eZone

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapLayout.SetLegendZonePositionNoRelayout", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Relays the layout settings save to the backup sheet
'-- Prerequisites : Me>Parent>MapBackupSheet resolves
'-- Invoked       : mmodCustomRibbon>RCbMapLayoutLegendPos, >RCbMapLayoutPaperSize, >RCbMapLayoutOrientation
'-- Args          : none
'----------------------------------------------------------
Public Sub SaveSettingsMapLayout()

    On Error GoTo ErrH:

    Me.Parent.MapBackupSheet.SaveSettingsMapLayout

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapLayout.SaveSettingsMapLayout", Err.Description, Erl
    
End Sub

'----------------------------------------------------------
'-- Purpose       : Sets PageSetup.PrintArea to enclose the map and its legend zone,
'                   leaving out the backup data hosted on the same sheet
'-- Prerequisites : the back frame shape exists (exits silently otherwise)
'-- Invoked       : mmodCustomRibbon>RCbMapLayoutLegendPos, >RCbMapLayoutPaperSize, >RCbMapLayoutOrientation ;
'                   mxUfCtrlEventsHFormatting2>LgdZone
'-- N.B           : it redraws the credits box first : the print area is computed on the shapes, so the
'                   box must be in place before it is measured. This procedure is the one point where the
'                   three paths above reaffirm it
'-- Args          : none
'----------------------------------------------------------
Public Sub SetPrintArea()

    On Error GoTo ErrH:

Dim oSheet              As Worksheet
Dim oFoundCell          As Range
Dim oBottomRightCell    As Range
Dim lLastRow            As Long, lLastCol As Long
Const lSCAN_COLS        As Long = 20        ' bounded window past the content
Const lSCAN_ROWS        As Long = 100

    Set oSheet = Me.ParentMap.MapSheet
    
'---- Credits box first : placed, then measured. Redrawn at every layout change, so an altered box does
'     not survive
    Me.ParentMap.BackgroundShapes.DrawCreditsBox

'---- Content bottom-right = deepest/rightmost drawn shape (Shape.BottomRightCell is O(1) :
'     no point-to-cell walk). Sector shapes sit inside the frame ; legends/groups may reach past it.
    Set oBottomRightCell = ContentBottomRightCell(oSheet)

'---- Extends by any stray user cell in a small window just past the content
'     (drawing phase : none ; keeps the backup blocks at rows 600/5000 out of range)
    On Error Resume Next
    Set oFoundCell = oSheet.Range(oSheet.Cells(1, 1), _
            oSheet.Cells(oBottomRightCell.Row + lSCAN_ROWS, oBottomRightCell.Column + lSCAN_COLS)) _
            .Find("*", , xlValues, , xlByRows, xlPrevious)
    If Not oFoundCell Is Nothing Then lLastRow = oFoundCell.Row
    Set oFoundCell = oSheet.Range(oSheet.Cells(1, 1), _
            oSheet.Cells(oBottomRightCell.Row + lSCAN_ROWS, oBottomRightCell.Column + lSCAN_COLS)) _
            .Find("*", , xlValues, , xlByColumns, xlPrevious)
    If Not oFoundCell Is Nothing Then lLastCol = oFoundCell.Column
    On Error GoTo ErrH:

    Set oBottomRightCell = oSheet.Cells( _
            Application.WorksheetFunction.Max(oBottomRightCell.Row, lLastRow), _
            Application.WorksheetFunction.Max(oBottomRightCell.Column, lLastCol))

'---- Print area from A1 ; PageSetup centering (SetPrintSettings) keeps the map+legend
'     roughly centered on the page
    Me.SetPrintSettings oSheet.Range(oSheet.Range("A1"), oBottomRightCell).Address

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapLayout.SetPrintArea", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : The bottom-right cell of the drawn content : the deepest/rightmost
'                   of all shapes on the sheet, read via Shape.BottomRightCell (O(1) each).
'                   Replaces the point-by-point CellAtPoint walk.
'-- Prerequisites : at least the back frame is drawn
'-- Invoked       : Me>SetPrintArea
'-- Args          : oSheet - the map sheet
'-- Returns       : the bottom-right cell of the shapes' bounding box
'----------------------------------------------------------
Private Function ContentBottomRightCell(ByVal oSheet As Worksheet) As Range

    On Error GoTo ErrH:

Dim oShp    As Shape
Dim oBR     As Range
Dim lRow    As Long, lCol As Long

    lRow = 1: lCol = 1
    For Each oShp In oSheet.Shapes
        Set oBR = oShp.BottomRightCell
        If oBR.Row > lRow Then lRow = oBR.Row
        If oBR.Column > lCol Then lCol = oBR.Column
    Next

    Set ContentBottomRightCell = oSheet.Cells(lRow, lCol)

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxMapLayout.ContentBottomRightCell", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Configures PageSetup for a ready-to-use print : print area, margins,
'                   centering, fit-to-page scaling
'-- Prerequisites : the paper size and the orientation are on the sheet (Lets of Me>PaperSize, >Orientation)
'-- Invoked       : Me>SetPrintArea
'-- Args          : sPrintArea - the address of the print area ; "" = left as it is
'-- N.B           : never sends the paper size here : in a PrintCommunication batch, some printers answer
'                   it with an error 1004 on the zoom
'----------------------------------------------------------
Public Sub SetPrintSettings(Optional ByVal sPrintArea As String = vbNullString)
    On Error GoTo ErrH:

Dim oSheet As Worksheet

    Set oSheet = Me.ParentMap.MapSheet

    Application.PrintCommunication = False
    
    With oSheet.PageSetup
        If Len(sPrintArea) > 0 Then .PrintArea = sPrintArea
        .CenterHorizontally = True
        .CenterVertically = True
        .LeftMargin = Application.CentimetersToPoints(1)
        .RightMargin = Application.CentimetersToPoints(1)
        .TopMargin = Application.CentimetersToPoints(1)
        .BottomMargin = Application.CentimetersToPoints(1)
        .HeaderMargin = 0
        .FooterMargin = 0
        .PrintGridlines = False
        .PrintHeadings = False
        .FitToPagesWide = 1
        .FitToPagesTall = 1
    End With
    
    Application.PrintCommunication = True

    Exit Sub
ErrH:
    Dim lErrN As Long, sErrSrc As String, sErrDesc As String, lErrLine As Long
    lErrN = Err.Number
    sErrSrc = Err.Source
    sErrDesc = Err.Description
    lErrLine = Erl
    On Error Resume Next
    Application.PrintCommunication = True
    On Error GoTo 0
    fmodErrors_RaiseError lErrN, sErrSrc, "mxMapLayout.SetPrintSettings", sErrDesc, lErrLine

End Sub


'----------------------------------------------------------
' Events (Class)
'----------------------------------------------------------

Private Sub Class_Initialize()

    cpLegendZonePosition = peOBJ_LGDSHP_ZNPOSTN_RIGHT        'default

End Sub
