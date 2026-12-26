VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "gpcTreeView"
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
' Class name    :   gpcTreeView
' Hierarchy     :   None
' Purpose       :   home-grown treeview. Model (roots, keyed lookup) + control-based
'                   renderer inside a host Frame.
'                   The renderer is virtual and recycling : the shown rows are flattened
'                   into a list, only the slice intersecting the viewport gets controls,
'                   and those controls are a pool - created once, rebound at every render,
'                   never destroyed while the tree is in use. See the N.B. on Refresh.
' Depends on    :   gpcTreeNode (model), gpcTreeNodeUI (per-row controls & events), MSForms
'
'------------------------------------------------------------------------------


'--------------------------------------
' Enumerations
'--------------------------------------
' Public  Enum ceFCT_TRNODE_CHCKMDES                                                  : the three check states of a node : unchecked, checked, greyed
'--------------------------------------

'--------------------------------------
' Properties
'--------------------------------------
' TreeControl                           MSForms.Frame                       Read-Write  : the host Frame the tree renders into
' CheckBoxes                            Boolean                             Read-Write  : whether nodes show checkboxes (tri-state unsupported)
' Nodes                                 Collection                          Read-Only   : every node, keyed by Key (lookup)
' RootNodes                             Collection                          Read-Only   : the visible root nodes (1-based)
' SelectedNode                          gpcTreeNode                         Read-Only   : the selected node (held on the node, not on its UI)
' DefaultExpanded                       Boolean                             Read-Write  : expansion state given to every node at AddChild
'--------------------------------------

'--------------------------------------
' Events (Class objects)
'--------------------------------------
' Public  NodeSelected                  (ByVal oNode As gpcTreeNode)                    : a node was selected
' Public  NodeExpandChanged             (ByVal oNode As gpcTreeNode)                    : a node was expanded or collapsed
' Public  NodeCheckChanged              (ByVal oNode As gpcTreeNode)                    : a node's checkbox changed
'--------------------------------------

'--------------------------------------
' Methods
'--------------------------------------
' === Lifecycle (public) ===
' Public  AddRoot                       (Optional ByVal sKey As String, _
'                                        Optional ByVal vCaption As Variant) _
'                                                                       As gpcTreeNode  : adds a root node and returns it
' Public  NodesClear                    ()                                              : drops every node and every rendered control
' Public  TerminateTree                 ()                                              : cleanup : clears the nodes and releases the host frame
' Public  Refresh                       ()                                              : re-flattens the shown rows and rebinds the viewport slice
'
' Friend  RepaintNode                   (ByVal oNode As gpcTreeNode)                    : syncs one node's checkbox control
' Friend  RefreshFromUI                 ()                                              : re-render requested by a row UI
' Friend  NotifyExpandChanged           (ByVal oNode As gpcTreeNode)                    : relays an expand toggle to the form
' Friend  NotifyCheckChanged            (ByVal oNode As gpcTreeNode)                    : relays a check-state change to the form
' Friend  SelectNodeUI                  (ByVal oUI As gpcTreeNodeUI)                    : moves the visual selection
' Public  RevealByKey                   (ByVal sKey As String) As Boolean               : expands every ancestor of a node (by Key)
' Public  SortAll                       ()                                              : sorts the whole tree
' Private SortNodeRec                   (ByVal oNode As gpcTreeNode)                    : sorts the given node
' Public  CollapseAll                   ()                                              : collapses the whole tree
' Private CollapseRec                   (ByVal oNode As gpcTreeNode)                    : collapses the given node
'
' === Virtual rendering (private) ===
' Private BuildRows                     ()                                              : flattens the shown rows (model only, no control created)
' Private FlattenBranch                 (ByVal oNode As gpcTreeNode, _
'                                        ByVal lLevel As Long, _
'                                        ByVal lParentRow As Long)                      : appends a row then its expanded children (recursive)
' Private RenderWindow                  (ByVal bForce As Boolean, _
'                                        Optional ByVal vViewTop As Variant)            : binds the viewport slice onto the pool
' Private PoolSlot                      (ByVal lSlot As Long) As gpcTreeNodeUI          : the slot's row UI, created on first use
' Private RenderLines                   (ByVal lFirst As Long, ByVal lLast As Long, _
'                                        ByVal sngTop As Single, _
'                                        ByVal sngBot As Single)                        : draws the window's connector lines, clipped to it
' Private DrawLineH                     (ByVal sngX1 As Single, _
'                                        ByVal sngX2 As Single, _
'                                        ByVal sngY As Single)                          : takes the next pooled horizontal line
' Private DrawLineV                     (ByVal sngX As Single, _
'                                        ByVal sngY1 As Single, _
'                                        ByVal sngY2 As Single)                         : takes the next pooled vertical line
' Private LineCtl                       (ByRef colPool As Collection, _
'                                        ByVal sPrefix As String, _
'                                        ByVal lIndex As Long) As MSForms.Label         : a pooled line control, created on first use
' Private HideSurplusLines              ()                                              : hides the pooled lines the render did not use
' Private RowTopOf                      (ByVal lRow As Long) As Single                  : Y of a row top, from its index alone
' Private RowMidOf                      (ByVal lRow As Long) As Single                  : Y of a row middle, from its index alone
' Private RowOfNode                     (ByVal oNode As gpcTreeNode) As Long            : row index of a node, -1 when not shown
' Private BoundUI                       (ByVal oNode As gpcTreeNode) As gpcTreeNodeUI   : the row UI currently showing a node, Nothing when none
' Private EnsureRowVisible              (ByVal lRow As Long)                            : scrolls the host frame so the row sits in the viewport
' Private PxSnap                        (ByVal sngV As Single) As Single                : snaps a coordinate to the pixel grid
' Private ClearRenderedControls         ()                                              : removes every rendered control and empties the pools
'
' === Events ===
' Private moFrame_Scroll                (...)                                           : the viewport moved -> rebinds the new slice
'--------------------------------------

Option Explicit

'---- Class events
Public Event NodeSelected(ByVal oNode As gpcTreeNode)
Public Event NodeExpandChanged(ByVal oNode As gpcTreeNode)
Public Event NodeCheckChanged(ByVal oNode As gpcTreeNode)

'---- Class properties variables
Private cpDefaultExpanded               As Boolean

'----- Class variables
'-- Model
Private moRootHolder                    As gpcTreeNode      'hidden parent of every root : gives visible roots Level 0
Private mcNodes                         As Collection       'every keyed node (lookup by Key)
'- Node check states. The greyed third state exists on tri-state trees only, and is a
'  deliberate hijack : it does not mean "partially checked children" but "NEIGHBOUR" -
'  a node drawn as inert context. Greying is local to a node, it never cascades
Public Enum ceFCT_TRNODE_CHCKMDES
    peFCT_TRNODE_CHCKMDE_UNCHECKED = 0
    peFCT_TRNODE_CHCKMDE_CHECKED = -1
    peFCT_TRNODE_CHCKMDE_GREYED = 1
End Enum

Private mbCheckBoxes                    As Boolean
Private mbTriState                      As Boolean
'-- Renderer
'   WithEvents : the frame's own Scroll event is what drives the virtual window. MSForms
'   raises it on scrollbar drags, clicks and arrow buttons - not on the mouse wheel, which
'   the MSForms Frame ignores altogether
Private WithEvents moFrame              As MSForms.Frame    'host control
Attribute moFrame.VB_VarHelpID = -1
'-- The pool : one gpcTreeNodeUI per row the viewport can show, created on demand and
'   rebound at every render. Nothing here is ever destroyed while the tree is in use
Private mcPool                          As Collection       'gpcTreeNodeUI, 1-based slot index
Private mcLinesH                        As Collection       'MSForms.Label, pooled
Private mcLinesV                        As Collection       'MSForms.Label, pooled
Private mlLinesHUsed                    As Long
Private mlLinesVUsed                    As Long
Private mdctBound                       As gpcDictionary    'CStr(ObjPtr(node)) -> the UI currently showing it
Private moSelectedNode                  As gpcTreeNode      'selection is held on the node : slots are rebound at every render
'-- Virtual window : the flattened rows the tree shows, and the slice bound to the pool
Private maRowNode()                     As gpcTreeNode
Private mlRowLevel()                    As Long
Private mlRowParent()                   As Long             'row index of the parent row, -1 for a root
Private mlRowLastKid()                  As Long             'row index of the last direct child row, -1 when none
Private mlRowCount                      As Long
Private mlBuiltFirst                    As Long             'slice currently bound, -1 when none
Private mlBuiltLast                     As Long
Private mbRendering                     As Boolean          'reentrance guard : moving ScrollTop fires Scroll

'---- Class constants
'-- Layout constants (points)
Private Const csngROW_H                 As Single = 13.5
Private Const csngINDENT                As Single = 13.5
Private Const csngMARGIN_TOP            As Single = 3
Private Const csngMARGIN_LEFT           As Single = 4
Private Const csngEXP_CENTER            As Single = 4.5     'expander center offset from the level X
Private Const clLINE_COLOR              As Long = &HC0C0C0
'-- Rows bound above and below the viewport : absorbs a small scroll without a rebind
Private Const clOVERSCAN_ROWS           As Long = 8


'----------------------------------------------------------
' Properties
'----------------------------------------------------------

''''''''''''''
' TreeControl : the host Frame the tree renders into (same assignment syntax as before)
''''''''''''''
Public Property Set TreeControl(ByVal oFrame As MSForms.Frame)
    '-- a new host means the pooled controls of the old one are gone : start empty
    Set mcPool = New Collection
    Set mcLinesH = New Collection
    Set mcLinesV = New Collection
    Set moFrame = oFrame
    If Not moFrame Is Nothing Then
        With moFrame
            .Caption = vbNullString
            .ScrollBars = fmScrollBarsVertical
            .KeepScrollBarsVisible = fmScrollBarsNone
        End With
    End If
End Property

Public Property Get TreeControl() As MSForms.Frame
    Set TreeControl = moFrame
End Property

''''''''''''''
' CheckBoxes : bTriState kept for signature compatibility, tri-state unsupported
''''''''''''''
Public Property Let CheckBoxes(ByRef bTriState As Boolean, ByVal bEnable As Boolean)
    mbTriState = bTriState
    mbCheckBoxes = bEnable
End Property

Public Property Get CheckBoxes(ByRef bTriState As Boolean) As Boolean
    CheckBoxes = mbCheckBoxes
End Property

''''''''''''''
' Nodes / RootNodes
''''''''''''''
Public Property Get Nodes() As Collection
    Set Nodes = mcNodes
End Property

Public Property Get RootNodes() As Collection
    If moRootHolder Is Nothing Then
        Set RootNodes = New Collection
    ElseIf moRootHolder.ChildNodes Is Nothing Then
        Set RootNodes = New Collection
    Else
        Set RootNodes = moRootHolder.ChildNodes
    End If
End Property

''''''''''''''
' SelectedNode
''''''''''''''
'-- Read from the node, never from a UI : the selected row may sit outside the bound slice,
'   and the slot that showed it may since have been rebound to another node
Public Property Get SelectedNode() As gpcTreeNode
    Set SelectedNode = moSelectedNode
End Property

''''''''''''''
' DefaultExpanded
''''''''''''''
'-- Expansion state given to every node at AddChild, True by default. It governs how many rows the tree
'   shows, not its speed : set it False before populating a big tree. AddChild reads it at each call,
'   so it is set after AddRoot and before the first AddChild
Public Property Let DefaultExpanded(ByVal bDefaultExpanded As Boolean)
    cpDefaultExpanded = bDefaultExpanded
End Property
Public Property Get DefaultExpanded() As Boolean
    DefaultExpanded = cpDefaultExpanded
End Property


'----------------------------------------------------------
' Methods
'----------------------------------------------------------


'--------------------------
' Lifecycle
'--------------------------

'----------------------------------------------------------
'-- Purpose       : Adds a root node (the hidden holder gives visible roots Level 0)
'                   and returns it.
'-- Prerequisites : none
'-- Invoked       : public API
'-- Args          : sKey     - optional node key
'                   vCaption - optional caption
'-- Returns       : the new root gpcTreeNode
'----------------------------------------------------------
Public Function AddRoot(Optional ByVal sKey As String, Optional ByVal vCaption As Variant) As gpcTreeNode

    On Error GoTo ErrH:

    If moRootHolder Is Nothing Then
        Set moRootHolder = New gpcTreeNode
        Set moRootHolder.Tree = Me
    End If
    Set AddRoot = moRootHolder.AddChild(sKey, vCaption)

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "gpcTreeView.AddRoot", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Drops every node and every rendered control.
'-- Prerequisites : none
'-- Invoked       : Me>TerminateTree ; public API
'-- Args          : none
'-- N.B           : this is the one place that destroys controls, and it is reached from a
'                   form rebuilding its tree - never from a tree control's own event, which
'                   is what makes the destruction safe here and nowhere else
'----------------------------------------------------------
Public Sub NodesClear()

    On Error GoTo ErrH:

Dim oNode As gpcTreeNode

    ClearRenderedControls
    '-- break the node-side refs (node->tree, parent<->child) : the node island would otherwise survive the teardown
    For Each oNode In mcNodes
        oNode.ReleaseTreeRefs
    Next oNode
    If Not moRootHolder Is Nothing Then moRootHolder.ReleaseTreeRefs   'bare New : never registered in mcNodes
    Set mcNodes = New Collection
    Set moRootHolder = Nothing
    Set moSelectedNode = Nothing
    '-- the flattened rows held the last references to the dropped nodes
    mlRowCount = 0
    mlBuiltFirst = -1
    mlBuiltLast = -1
    Erase maRowNode
    Erase mlRowLevel
    Erase mlRowParent
    Erase mlRowLastKid

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "gpcTreeView.NodesClear", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Clears the nodes and releases the host frame.
'-- Prerequisites : none
'-- Invoked       : public API
'-- Args          : none
'----------------------------------------------------------
Public Sub TerminateTree()

    On Error Resume Next
    NodesClear
    Set moFrame = Nothing

End Sub

'----------------------------------------------------------
'-- Purpose       : Re-flattens the rows the tree shows, sizes the scrollable canvas to
'                   all of them, then binds the viewport slice onto the pooled controls.
'-- Prerequisites : TreeControl set.
'-- Invoked       : Me>CollapseAll, >RefreshFromUI, >RevealByKey ; public API
'-- Args          : none
'-- N.B           : the renderer binds a window of rows : the cost follows the viewport, not the tree,
'                   since creating the MSForms controls of tens of thousands of rows would take minutes
'-- N.B           : the controls come from a pool, created once and rebound : MSForms refuses to have the
'                   control that is dispatching an event destroyed or hidden, which an expander click
'                   asking for a render would do
'----------------------------------------------------------
Public Sub Refresh()

    On Error GoTo ErrH:

Dim sngScrollTop As Single

    If moFrame Is Nothing Then Exit Sub

    sngScrollTop = moFrame.ScrollTop

    BuildRows

'---- The canvas measures the whole tree - the scrollbar must, even though only the slice
'     holds bound controls
    mbRendering = True
    With moFrame
        .ScrollHeight = csngMARGIN_TOP + (mlRowCount + 1) * csngROW_H
        If .ScrollHeight > .InsideHeight Then
            If sngScrollTop > .ScrollHeight - .InsideHeight Then sngScrollTop = .ScrollHeight - .InsideHeight
            If sngScrollTop < 0 Then sngScrollTop = 0
            .ScrollTop = sngScrollTop
        Else
            .ScrollTop = 0
        End If
    End With
    mbRendering = False

    RenderWindow True

    Exit Sub

ErrH:
    mbRendering = False
    fmodErrors_RaiseError Err.Number, Err.Source, "gpcTreeView.Refresh", Err.Description, Erl

End Sub


'--------------------------
' Virtual rendering
'--------------------------

'----------------------------------------------------------
'-- Purpose       : Flattens into parallel arrays every row the tree shows - a node whose
'                   ancestors are all expanded. Pure model walk : no control is touched,
'                   so it costs no COM at all.
'-- Prerequisites : none
'-- Invoked       : Me>Refresh
'-- Args          : none
'----------------------------------------------------------
Private Sub BuildRows()

    On Error GoTo ErrH:

Dim oRoot As gpcTreeNode
Dim lCap  As Long

    mlRowCount = 0
    mlBuiltFirst = -1
    mlBuiltLast = -1

'---- One slot per node is always enough : a node shows at most one row
    lCap = 0
    If Not mcNodes Is Nothing Then lCap = mcNodes.Count
    ReDim maRowNode(0 To lCap)
    ReDim mlRowLevel(0 To lCap)
    ReDim mlRowParent(0 To lCap)
    ReDim mlRowLastKid(0 To lCap)

    If moRootHolder Is Nothing Then Exit Sub
    If moRootHolder.ChildNodes Is Nothing Then Exit Sub

    For Each oRoot In moRootHolder.ChildNodes
        FlattenBranch oRoot, 0, -1
    Next oRoot

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "gpcTreeView.BuildRows", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Appends one node's row, then its children's rows when it is expanded.
'-- Prerequisites : the row arrays are dimensioned
'-- Invoked       : Me>BuildRows
'-- Args          : oNode      - the node to append
'                   lLevel     - its depth
'                   lParentRow - the row index of its parent, -1 for a root
'----------------------------------------------------------
Private Sub FlattenBranch(ByVal oNode As gpcTreeNode, ByVal lLevel As Long, ByVal lParentRow As Long)

    On Error GoTo ErrH:

Dim oChild As gpcTreeNode
Dim lMe    As Long

    lMe = mlRowCount
    Set maRowNode(lMe) = oNode
    mlRowLevel(lMe) = lLevel
    mlRowParent(lMe) = lParentRow
    mlRowLastKid(lMe) = -1
    mlRowCount = mlRowCount + 1

    If oNode.Expanded And Not oNode.ChildNodes Is Nothing Then
        For Each oChild In oNode.ChildNodes
            '-- the row FlattenBranch is about to write : after the loop this holds the
            '   last direct child, which is where the branch trunk stops
            mlRowLastKid(lMe) = mlRowCount
            FlattenBranch oChild, lLevel + 1, lMe
        Next oChild
    End If

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "gpcTreeView.FlattenBranch", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Binds the rows intersecting the viewport (plus an overscan margin) onto
'                   the pooled row UIs, and hides the slots the slice does not need.
'-- Prerequisites : BuildRows ran ; TreeControl set
'-- Invoked       : Me>moFrame_Scroll, >Refresh, >RevealByKey
'-- Args          : bForce   - rebinds even when the slice did not move
'                   vViewTop - the viewport top to bind against. MSForms raises Scroll before
'                              committing the move, so the Scroll handler passes
'                              ScrollTop + ActualDy ; by default, the property
'----------------------------------------------------------
Private Sub RenderWindow(ByVal bForce As Boolean, Optional ByVal vViewTop As Variant)

    On Error GoTo ErrH:

Dim lFirst  As Long
Dim lLast   As Long
Dim lSlot   As Long
Dim i       As Long
Dim oUI     As gpcTreeNodeUI
Dim oNode   As gpcTreeNode
Dim sngView As Single
Dim sngTop  As Single
Dim sngBot  As Single

    If moFrame Is Nothing Then Exit Sub

    If IsMissing(vViewTop) Then
        sngView = moFrame.ScrollTop
    Else
        sngView = CSng(vViewTop)
    End If

    sngTop = sngView - clOVERSCAN_ROWS * csngROW_H
    sngBot = sngView + moFrame.InsideHeight + clOVERSCAN_ROWS * csngROW_H

    lFirst = Int((sngTop - csngMARGIN_TOP) / csngROW_H)
    lLast = Int((sngBot - csngMARGIN_TOP) / csngROW_H)
    If lFirst < 0 Then lFirst = 0
    If lLast > mlRowCount - 1 Then lLast = mlRowCount - 1

    If Not bForce Then
        If lFirst = mlBuiltFirst And lLast = mlBuiltLast Then Exit Sub
    End If

    mbRendering = True

    If mdctBound Is Nothing Then Set mdctBound = New gpcDictionary
    mdctBound.RemoveAll

'---- One pooled slot per row of the slice : bound, never built
    lSlot = 0
    For i = lFirst To lLast
        lSlot = lSlot + 1
        Set oNode = maRowNode(i)
        Set oUI = PoolSlot(lSlot)
        oUI.Bind oNode, csngMARGIN_LEFT + mlRowLevel(i) * csngINDENT, RowTopOf(i)
        Set mdctBound.Item(CStr(ObjPtr(oNode))) = oUI
        '-- the selection is held on the node : a slot shows another node from one render to the next
        If moSelectedNode Is Nothing Then
            oUI.ShowSelected False
        ElseIf oNode Is moSelectedNode Then
            oUI.ShowSelected True
        Else
            oUI.ShowSelected False
        End If
    Next i

'---- The slots the slice does not need go spare. Typed variable, never
'     mcPool.Item(i).Unbind : a Collection hands back a Variant, the call goes through
'     IDispatch, and a friend member is not on that interface - error 438
    For i = lSlot + 1 To mcPool.Count
        Set oUI = mcPool.Item(i)
        oUI.Unbind
    Next i

    RenderLines lFirst, lLast, sngTop, sngBot

    mlBuiltFirst = lFirst
    mlBuiltLast = lLast

    mbRendering = False

    Exit Sub

ErrH:
    mbRendering = False
    fmodErrors_RaiseError Err.Number, Err.Source, "gpcTreeView.RenderWindow", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : The row UI of a pool slot, created on its first use.
'-- Prerequisites : TreeControl set
'-- Invoked       : Me>RenderWindow
'-- Args          : lSlot - the 1-based slot index
'-- Returns       : the gpcTreeNodeUI
'-- N.B           : the pool never shrinks. It is sized by the viewport - some thirty rows
'                   for a frame of a few hundred points - so it stops growing after the
'                   first full render, and a resized frame simply adds a few slots
'----------------------------------------------------------
Private Function PoolSlot(ByVal lSlot As Long) As gpcTreeNodeUI

    On Error GoTo ErrH:

Dim oUI As gpcTreeNodeUI

    If lSlot <= mcPool.Count Then
        Set PoolSlot = mcPool.Item(lSlot)
        Exit Function
    End If

    Set oUI = New gpcTreeNodeUI
    oUI.Create Me, moFrame, mbCheckBoxes, mbTriState, CStr(lSlot)
    mcPool.Add oUI
    Set PoolSlot = oUI

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "gpcTreeView.PoolSlot", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Draws the connector lines of the bound slice : one horizontal stub per
'                   row that has a parent, and the vertical trunks, clipped to the window.
'-- Prerequisites : the row arrays are filled
'-- Invoked       : Me>RenderWindow
'-- Args          : lFirst, lLast  - the bound slice
'                   sngTop, sngBot - its vertical extent, in frame coordinates
'-- N.B           : a trunk opened far above the window still crosses it, so every row up
'                   to lLast is tested. That test reads two Long arrays and touches no COM :
'                   35 000 iterations cost under a millisecond, one control costs 1,55
'----------------------------------------------------------
Private Sub RenderLines(ByVal lFirst As Long, ByVal lLast As Long, _
                        ByVal sngTop As Single, ByVal sngBot As Single)

    On Error GoTo ErrH:

Dim i       As Long
Dim lParent As Long
Dim lKid    As Long
Dim sngCtrX As Single
Dim sngKidX As Single
Dim sngY1   As Single
Dim sngY2   As Single

    mlLinesHUsed = 0
    mlLinesVUsed = 0

'---- Horizontal stubs : parent expander center -> the row's own X
    For i = lFirst To lLast
        lParent = mlRowParent(i)
        If lParent >= 0 Then
            sngCtrX = csngMARGIN_LEFT + mlRowLevel(lParent) * csngINDENT + csngEXP_CENTER
            sngKidX = csngMARGIN_LEFT + mlRowLevel(i) * csngINDENT
            'leaf rows : the horizontal line runs up to the checkbox/caption
            If maRowNode(i).ChildNodes Is Nothing Then sngKidX = sngKidX + 9
            DrawLineH sngCtrX, sngKidX, RowMidOf(i)
        End If
    Next i

'---- Vertical trunks : from a branch row down to the middle of its last direct child
    For i = 0 To lLast
        lKid = mlRowLastKid(i)
        If lKid >= lFirst Then
            sngY1 = RowTopOf(i) + csngROW_H - 1.5
            sngY2 = RowMidOf(lKid)
            If sngY1 < sngTop Then sngY1 = sngTop
            If sngY2 > sngBot Then sngY2 = sngBot
            If sngY2 > sngY1 Then
                sngCtrX = csngMARGIN_LEFT + mlRowLevel(i) * csngINDENT + csngEXP_CENTER
                DrawLineV sngCtrX, sngY1, sngY2
            End If
        End If
    Next i

    HideSurplusLines

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "gpcTreeView.RenderLines", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Takes the next pooled horizontal line and places it.
'-- Prerequisites : TreeControl set
'-- Invoked       : Me>RenderLines
'-- Args          : sngX1, sngX2 - the horizontal extent
'                   sngY         - the vertical position
'----------------------------------------------------------
Private Sub DrawLineH(ByVal sngX1 As Single, ByVal sngX2 As Single, ByVal sngY As Single)

    On Error GoTo ErrH:

Dim oL As MSForms.Label

    mlLinesHUsed = mlLinesHUsed + 1
    Set oL = LineCtl(mcLinesH, "mxTvLnH", mlLinesHUsed)
    With oL
        If .Left <> PxSnap(sngX1) Then .Left = PxSnap(sngX1)
        If .top <> PxSnap(sngY) Then .top = PxSnap(sngY)
        If .Width <> PxSnap(sngX2 - sngX1) Then .Width = PxSnap(sngX2 - sngX1)
        If .Height <> 0.75 Then .Height = 0.75
        If Not .Visible Then .Visible = True
    End With

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "gpcTreeView.DrawLineH", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Takes the next pooled vertical line and places it.
'-- Prerequisites : TreeControl set
'-- Invoked       : Me>RenderLines
'-- Args          : sngX         - the horizontal position
'                   sngY1, sngY2 - the vertical extent
'----------------------------------------------------------
Private Sub DrawLineV(ByVal sngX As Single, ByVal sngY1 As Single, ByVal sngY2 As Single)

    On Error GoTo ErrH:

Dim oL As MSForms.Label

    mlLinesVUsed = mlLinesVUsed + 1
    Set oL = LineCtl(mcLinesV, "mxTvLnV", mlLinesVUsed)
    With oL
        If .Left <> PxSnap(sngX) Then .Left = PxSnap(sngX)
        If .top <> PxSnap(sngY1) Then .top = PxSnap(sngY1)
        If .Width <> 0.75 Then .Width = 0.75
        If .Height <> PxSnap(sngY2 - sngY1) Then .Height = PxSnap(sngY2 - sngY1)
        If Not .Visible Then .Visible = True
    End With

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "gpcTreeView.DrawLineV", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : A pooled line control, created on its first use.
'-- Prerequisites : TreeControl set
'-- Invoked       : Me>DrawLineH, >DrawLineV
'-- Args          : cPool - the pool to draw from
'                   sPrefix - the control-name prefix
'                   lIndex  - the 1-based index in that pool
'-- Returns       : the Label
'----------------------------------------------------------
Private Function LineCtl(ByRef cPool As Collection, _
                         ByVal sPrefix As String, _
                         ByVal lIndex As Long) As MSForms.Label

    On Error GoTo ErrH:

Dim oL As MSForms.Label

    If lIndex <= cPool.Count Then
        Set LineCtl = cPool.Item(lIndex)
        Exit Function
    End If

    Set oL = moFrame.Controls.Add("Forms.Label.1", sPrefix & lIndex, True)
    With oL
        .Caption = vbNullString
        .BackStyle = fmBackStyleOpaque: .BackColor = clLINE_COLOR
        .BorderStyle = fmBorderStyleNone
    End With
    cPool.Add oL
    Set LineCtl = oL

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "gpcTreeView.LineCtl", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Hides the pooled lines this render did not use.
'-- Prerequisites : none
'-- Invoked       : Me>RenderLines
'-- Args          : none
'----------------------------------------------------------
Private Sub HideSurplusLines()

    On Error GoTo ErrH:

Dim i  As Long
Dim oL As MSForms.Label

    For i = mlLinesHUsed + 1 To mcLinesH.Count
        Set oL = mcLinesH.Item(i)
        If oL.Visible Then oL.Visible = False
    Next i
    For i = mlLinesVUsed + 1 To mcLinesV.Count
        Set oL = mcLinesV.Item(i)
        If oL.Visible Then oL.Visible = False
    Next i

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "gpcTreeView.HideSurplusLines", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Y of a row top / middle. Rows are a fixed height, so a position is a
'                   pure function of the index : no walk, no accumulator.
'-- Prerequisites : none
'-- Invoked       : Me>EnsureRowVisible, >RenderLines, >RenderWindow
'-- Args          : lRow - the row index
'-- Returns       : the Y coordinate in frame coordinates
'----------------------------------------------------------
Private Function RowTopOf(ByVal lRow As Long) As Single
    RowTopOf = csngMARGIN_TOP + lRow * csngROW_H
End Function

Private Function RowMidOf(ByVal lRow As Long) As Single
    RowMidOf = csngMARGIN_TOP + lRow * csngROW_H + csngROW_H / 2
End Function


'--------------------------
' Friend surface (model / row-UI callbacks)
'--------------------------

'----------------------------------------------------------
'-- Purpose       : Syncs the checkbox control of a node.
'                   Tolerant lookup : a node folded away or outside the bound slice has no
'                   row UI, and that is legitimate.
'-- Prerequisites : none
'-- Invoked       : gpcTreeNode>Checked
'-- Args          : oNode - the model node whose checkbox to sync
'----------------------------------------------------------
Friend Sub RepaintNode(ByVal oNode As gpcTreeNode)

    On Error GoTo ErrH:

Dim oUI As gpcTreeNodeUI

    Set oUI = BoundUI(oNode)
    If Not oUI Is Nothing Then oUI.SyncCheck

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "gpcTreeView.RepaintNode", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : The row UI currently showing a node, Nothing when none does.
'-- Prerequisites : none
'-- Invoked       : Me>RepaintNode, >RevealByKey, >SelectNodeUI
'-- Args          : oNode - the node to look up
'-- Returns       : the gpcTreeNodeUI, or Nothing
'----------------------------------------------------------
Private Function BoundUI(ByVal oNode As gpcTreeNode) As gpcTreeNodeUI

    On Error GoTo ErrH:

    If mdctBound Is Nothing Then Exit Function
    If oNode Is Nothing Then Exit Function
    If Not mdctBound.Exists(CStr(ObjPtr(oNode))) Then Exit Function
    Set BoundUI = mdctBound.Item(CStr(ObjPtr(oNode)))

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "gpcTreeView.BoundUI", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Re-render requested by a row UI (expander click / caption dbl-click).
'-- Prerequisites : none
'-- Invoked       : gpcTreeNodeUI>moExp_Click, >moLbl_DblClick
'-- Args          : none
'----------------------------------------------------------
Friend Sub RefreshFromUI()
    '-- a second click landing while a render runs would rebind the slots under the first
    '   one's feet. The Scroll handler is guarded the same way
    If mbRendering Then Exit Sub
    Refresh
End Sub

'----------------------------------------------------------
'-- Purpose       : Announces that a node's expand state was toggled from its UI.
'-- Invoked       : gpcTreeNodeUI>moExp_Click, >moLbl_DblClick
'-- Args          : oNode - the toggled node (its Expanded already holds the new value)
'----------------------------------------------------------
Friend Sub NotifyExpandChanged(ByVal oNode As gpcTreeNode)
    RaiseEvent NodeExpandChanged(oNode)
End Sub

'----------------------------------------------------------
'-- Purpose       : Relays a check-state change from a row UI to the form
'-- Prerequisites : none
'-- Invoked       : gpcTreeNodeUI>moChk_Change
'-- Args          : oNode - the node whose Checked just changed (cascades raise once,
'                   from the clicked node)
'----------------------------------------------------------
Friend Sub NotifyCheckChanged(ByVal oNode As gpcTreeNode)
    RaiseEvent NodeCheckChanged(oNode)
End Sub

'----------------------------------------------------------
'-- Purpose       : Moves the visual selection (caption highlight) to a row UI, and keeps
'                   it on that node so a re-render can put it back.
'-- Prerequisites : none
'-- Invoked       : Me>RevealByKey ; gpcTreeNodeUI>moLbl_Click ; ufMapsInfos>coMapsTrvw_NodeSelected (Nothing : withdraws the selection)
'-- Args          : oUI - the row UI to select (Nothing clears)
'----------------------------------------------------------
Friend Sub SelectNodeUI(ByVal oUI As gpcTreeNodeUI)

    On Error GoTo ErrH:

Dim oPrevUI As gpcTreeNodeUI

'---- The previously selected row may have been rebound to another node : the lookup is
'     tolerant on purpose, the state that matters lives on the node
    Set oPrevUI = BoundUI(moSelectedNode)
    If Not oPrevUI Is Nothing Then oPrevUI.ShowSelected False

    Set moSelectedNode = Nothing
    If oUI Is Nothing Then Exit Sub

    Set moSelectedNode = oUI.Node
    oUI.ShowSelected True
    RaiseEvent NodeSelected(moSelectedNode)

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "gpcTreeView.SelectNodeUI", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Expands every ancestor of a node (by Key) so it becomes visible,
'                   scrolls it into the viewport, then moves the selection onto it. Does
'                   not lazy-load : the caller must have populated the branch first.
'-- Prerequisites : the node already exists in mcNodes.
'-- Invoked       : public API
'-- Args          : sKey - the node Key to reveal and select
'-- Returns       : True if the node was found, revealed and selected
'----------------------------------------------------------
Public Function RevealByKey(ByVal sKey As String) As Boolean

    On Error GoTo ErrH:

Dim oNode As gpcTreeNode
Dim anc   As gpcTreeNode
Dim oUI   As gpcTreeNodeUI
Dim lRow  As Long

    On Error Resume Next
    Set oNode = mcNodes(sKey)
    On Error GoTo ErrH:
    If oNode Is Nothing Then Exit Function

    Set anc = oNode.parentNode
    Do While Not anc Is Nothing
        anc.Expanded = True
        Set anc = anc.parentNode
    Loop

    Refresh

    lRow = RowOfNode(oNode)
    If lRow < 0 Then Exit Function

'---- Scrolling moves the window : the row must be bound before its UI can be looked up
    EnsureRowVisible lRow
    RenderWindow False

    Set oUI = BoundUI(oNode)
    If oUI Is Nothing Then Exit Function

    SelectNodeUI oUI
    RevealByKey = True

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "gpcTreeView.RevealByKey", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Row index of a node among the rows the tree shows.
'-- Prerequisites : BuildRows ran
'-- Invoked       : Me>RevealByKey
'-- Args          : oNode - the node to locate
'-- Returns       : the row index, -1 when the node is folded away
'----------------------------------------------------------
Private Function RowOfNode(ByVal oNode As gpcTreeNode) As Long

    On Error GoTo ErrH:

Dim i As Long

    RowOfNode = -1
    For i = 0 To mlRowCount - 1
        If maRowNode(i) Is oNode Then
            RowOfNode = i
            Exit Function
        End If
    Next i

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "gpcTreeView.RowOfNode", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Scrolls the host frame so the row sits within the visible band
'                   (no-op if already visible)
'-- Prerequisites : the canvas is sized (Refresh ran)
'-- Invoked       : Me>RevealByKey
'-- Args          : lRow - the row index
'----------------------------------------------------------
Private Sub EnsureRowVisible(ByVal lRow As Long)

    On Error GoTo ErrH:

Dim sngY   As Single
Dim sngNew As Single

    If moFrame Is Nothing Then Exit Sub
    If lRow < 0 Then Exit Sub

    With moFrame
        If .ScrollHeight <= .InsideHeight Then Exit Sub          'no scrollbar
        sngY = RowTopOf(lRow)
        sngNew = .ScrollTop
        If sngY < .ScrollTop Then sngNew = sngY
        If sngY + csngROW_H > .ScrollTop + .InsideHeight Then sngNew = sngY + csngROW_H - .InsideHeight
        If sngNew < 0 Then sngNew = 0
        If sngNew > .ScrollHeight - .InsideHeight Then sngNew = .ScrollHeight - .InsideHeight
        mbRendering = True
        .ScrollTop = sngNew
        mbRendering = False
    End With

    Exit Sub

ErrH:
    mbRendering = False
    fmodErrors_RaiseError Err.Number, Err.Source, "gpcTreeView.EnsureRowVisible", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Sorts the whole tree (roots + all present descendants) by caption, one pass
'-- Prerequisites : none
'-- Invoked       : public API
'-- Args          : none
'----------------------------------------------------------
Public Sub SortAll()

    On Error GoTo ErrH:

    If Not moRootHolder Is Nothing Then SortNodeRec moRootHolder

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "gpcTreeView.SortAll", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Sorts the given node
'-- Prerequisites : none
'-- Invoked       : Me>SortAll
'-- Args          : Node to sort
'----------------------------------------------------------
Private Sub SortNodeRec(ByVal oNode As gpcTreeNode)

    On Error GoTo ErrH:

    oNode.Sort
    If Not oNode.ChildNodes Is Nothing Then
        Dim ch As gpcTreeNode
        For Each ch In oNode.ChildNodes
            SortNodeRec ch
        Next
    End If

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "gpcTreeView.SortNodeRec", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Collapses every node (roots stay visible, everything under them hidden), then repaints.
'-- Prerequisites : none
'-- Invoked       : public API
'-- Args          : none
'----------------------------------------------------------
Public Sub CollapseAll()

    On Error GoTo ErrH:

Dim oRoot As gpcTreeNode

    If Not moRootHolder Is Nothing Then
        If Not moRootHolder.ChildNodes Is Nothing Then
            For Each oRoot In moRootHolder.ChildNodes
                CollapseRec oRoot
            Next
        End If
    End If
    Refresh
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "gpcTreeView.CollapseAll", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Collapse the given node
'-- Prerequisites : none
'-- Invoked       : Me>CollapseAll
'-- Args          : Node to collapse
'----------------------------------------------------------
Private Sub CollapseRec(ByVal oNode As gpcTreeNode)

    On Error GoTo ErrH:

    oNode.Expanded = False
    If Not oNode.ChildNodes Is Nothing Then
        Dim ch As gpcTreeNode
        For Each ch In oNode.ChildNodes
            CollapseRec ch
        Next
    End If

 Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "gpcTreeView.CollapseRec", Err.Description, Erl

End Sub


'----------------------------------------------------------
' Private helpers (rendering)
'----------------------------------------------------------

'----------------------------------------------------------
'-- Purpose       : Snaps a coordinate to the physical pixel grid (0.75 pt = 1 px at 96 dpi)
'                   so 1-px line labels stay on pixel boundaries (else GDI renders some 2 px).
'-- Prerequisites : none
'-- Invoked       : Me>DrawLineH, >DrawLineV
'-- Args          : sngV - the coordinate
'-- Returns       : the snapped coordinate
'----------------------------------------------------------
Private Function PxSnap(ByVal sngV As Single) As Single
    PxSnap = Int(sngV / 0.75 + 0.5) * 0.75
End Function

'----------------------------------------------------------
'-- Purpose       : Removes every rendered control from the frame (it only ever holds ours)
'                   and empties the pools.
'-- Prerequisites : none
'-- Invoked       : Me>NodesClear
'-- Args          : none
'-- N.B           : the only destruction in the class, reached from a form rebuilding its tree, never from
'                   a tree control's own event : MSForms refuses to have the control that is dispatching
'                   an event destroyed or hidden
'----------------------------------------------------------
Private Sub ClearRenderedControls()

    On Error GoTo ErrH:

    Set mcPool = New Collection
    Set mcLinesH = New Collection
    Set mcLinesV = New Collection
    mlLinesHUsed = 0
    mlLinesVUsed = 0
    If Not mdctBound Is Nothing Then mdctBound.RemoveAll
    If moFrame Is Nothing Then Exit Sub
    Do While moFrame.Controls.Count > 0
        moFrame.Controls.Remove moFrame.Controls.Count - 1
    Loop

    Exit Sub

ErrH:
    Dim sDesc As String: sDesc = Err.Description
    If Err.Number = 444 Then
        sDesc = "The tree host frame '" & IIf(moFrame Is Nothing, "?", moFrame.Name) & "' must be EMPTY " & _
                "at design time : it holds a design-time control that Controls.Remove cannot delete. " & _
                "Remove every control from that frame in the designer - the tree adds its own controls at runtime."
    End If
    fmodErrors_RaiseError Err.Number, Err.Source, "gpcTreeView.ClearRenderedControls", sDesc, Erl

End Sub


'----------------------------------------------------------
' Controls events
'----------------------------------------------------------

'----------------------------------------------------------
'-- Purpose       : The viewport moved : rebinds the slice that is under it.
'-- Prerequisites : none
'-- Invoked       : MSForms Frame Scroll (WithEvents)
'-- Args          : the MSForms scroll arguments. ActualDy is the one that matters : the
'                   event is raised before ScrollTop is committed, so the committed position
'                   is ScrollTop + ActualDy
'-- N.B           : an event handler never raises into MSForms - it displays
'----------------------------------------------------------
Private Sub moFrame_Scroll(ByVal ActionX As MSForms.fmScrollAction, _
                           ByVal ActionY As MSForms.fmScrollAction, _
                           ByVal RequestDx As Single, ByVal RequestDy As Single, _
                           ByVal ActualDx As MSForms.ReturnSingle, ByVal ActualDy As MSForms.ReturnSingle)
    On Error GoTo ErrH:
    If mbRendering Then Exit Sub
    If mlRowCount = 0 Then Exit Sub
    RenderWindow False, moFrame.ScrollTop + ActualDy
    Exit Sub
ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "gpcTreeView.moFrame_Scroll", Err.Description, Erl
End Sub


'----------------------------------------------------------
' Events (Class)
'----------------------------------------------------------

'----------------------------------------------------------
'-- Purpose       : Initializes the keyed Nodes collection and the empty pools.
'-- Prerequisites : none
'-- Invoked       : VBA (New gpcTreeView)
'-- Args          : none
'----------------------------------------------------------
Private Sub Class_Initialize()
    #If mxDEBUG Then
    plGpcTreeViewInstances = plGpcTreeViewInstances + 1
    #End If
    Set mcNodes = New Collection
    Set mcPool = New Collection
    Set mcLinesH = New Collection
    Set mcLinesV = New Collection
    Set mdctBound = New gpcDictionary
    cpDefaultExpanded = True
    mlBuiltFirst = -1
    mlBuiltLast = -1
End Sub
Private Sub Class_Terminate()
    #If mxDEBUG Then
    plGpcTreeViewInstances = plGpcTreeViewInstances - 1
    #End If
End Sub
