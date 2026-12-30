VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "gpcTreeNode"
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
' Class name    :   gpcTreeNode
' Hierarchy     :   gpcTreeView > gpcTreeNode
' Purpose       :   one node of gpcTreeView (key, caption, checked/expanded state, children)
' Depends on    :   gpcTreeView
'
'------------------------------------------------------------------------------


'--------------------------------------
' Properties
'--------------------------------------
' Key                                   String                              Read-Write  : the node key (unique in the tree)
' Caption                               String                              Read-Write  : the node display caption
' Checked                               Long                                Read-Write  : checked state (0 / -1) ; setting repaints via the tree
' Expanded                              Boolean                             Read-Write  : whether the node shows its children
' Bold                                  Boolean                             Read-Write  : the caption is drawn bold
' Tree                                  gpcTreeView                         Friend R/W  : the owning tree
' ParentNode                            gpcTreeNode                         Read-Only   : the parent node (Nothing on a root ; Friend Set)
' ChildNodes                            Collection                          Read-Only   : the child nodes (Nothing on a leaf ; Friend Set)
' Level                                 Long                                Read-Only   : depth : visible root = 0 (Friend Let)
'--------------------------------------

'--------------------------------------
' Methods
'--------------------------------------
' Public  AddChild                      (Optional ByVal sKey As String, _
'                                        Optional ByVal vCaption As Variant) _
'                                                                       As gpcTreeNode  : adds a child node and returns it
' Public  ClearChildNodes               ()                                              : drops the child collection (back to the leaf contract)
' Public  SetCheckedCascade             (ByVal lChecked As Long)                        : (un)checks this node and its whole subtree
' Public  Sort                          () As Boolean                                   : sorts the immediate children by caption (one level)
' Friend  ReleaseTreeRefs               ()                                              : breaks node side references
'--------------------------------------

Option Explicit


'----- Class variables
Private moTree              As gpcTreeView
Private moParentNode        As gpcTreeNode
Private mcChildNodes        As Collection      'lazy : stays Nothing until the first AddChild (leaf contract)
Private msKey               As String
Private msCaption           As String
Private mlChecked           As Long            'ceFCT_TRNODE_CHCKMDES : 0 unchecked, -1 checked, 1 greyed (= neighbour hijack, tri-state trees only)
Private mbExpanded          As Boolean
Private mbBold              As Boolean
Private mlLevel             As Long            'depth, stamped at AddChild (nodes are never re-parented)


'----------------------------------------------------------
' Properties
'----------------------------------------------------------

'--------------------------
' Identity / display
'--------------------------

''''''''''''''
' Key
''''''''''''''
Public Property Get Key() As String
    Key = msKey
End Property
Public Property Let Key(ByVal sKey As String)
    msKey = sKey
End Property

''''''''''''''
' Caption
''''''''''''''
Public Property Get Caption() As String
    Caption = msCaption
End Property
Public Property Let Caption(ByVal sCaption As String)
    msCaption = sCaption
End Property

'--------------------------
' State
'--------------------------

''''''''''''''
' Checked
''''''''''''''
Public Property Get Checked() As Long
    Checked = mlChecked
End Property
Public Property Let Checked(ByVal lChecked As Long)   'app assigns Boolean too : True->-1, False->0
    mlChecked = lChecked
    '-- setting Checked shows at once (same visible behavior as the replaced component) : the
    '   form-level cascades (SelectAll, group/level combos) repaint nothing themselves.
    If Not moTree Is Nothing Then moTree.RepaintNode Me
End Property

''''''''''''''
' Expanded
''''''''''''''
Public Property Get Expanded() As Boolean
    Expanded = mbExpanded
End Property
Public Property Let Expanded(ByVal bExpanded As Boolean)
    mbExpanded = bExpanded
End Property

''''''''''''''
' Bold
''''''''''''''
Public Property Get Bold() As Boolean
    Bold = mbBold
End Property
Public Property Let Bold(ByVal bBold As Boolean)
    mbBold = bBold
End Property

'--------------------------
' Hierarchy
'--------------------------

''''''''''''''
' Tree
''''''''''''''
Friend Property Get Tree() As gpcTreeView
    Set Tree = moTree
End Property
Friend Property Set Tree(ByVal oTree As gpcTreeView)
    Set moTree = oTree
End Property

''''''''''''''
' ParentNode
''''''''''''''
Public Property Get parentNode() As gpcTreeNode
    Set parentNode = moParentNode
End Property
Friend Property Set parentNode(ByVal oNode As gpcTreeNode)
    Set moParentNode = oNode
End Property

''''''''''''''
' ChildNodes
''''''''''''''
Public Property Get ChildNodes() As Collection
    Set ChildNodes = mcChildNodes            'Nothing on a leaf (callers test Is Nothing)
End Property
Friend Property Set ChildNodes(ByVal oColl As Collection)
    Set mcChildNodes = oColl                 'used by Sort to swap in the reordered collection
End Property

''''''''''''''
' Level
''''''''''''''
'-- depth : visible root = 0.
'   Stamped at AddChild (parent's level + 1) : O(1) reads, and the value can not go stale because this tree never re-parents a node.
Public Property Get Level() As Long
    Level = mlLevel
End Property
Friend Property Let Level(ByVal lLevel As Long)
    mlLevel = lLevel
End Property


'----------------------------------------------------------
' Methods
'----------------------------------------------------------

'----------------------------------------------------------
'-- Purpose       : Adds a child node, registers it in the tree-wide keyed Nodes
'                   collection, and returns it.
'-- Prerequisites : Tree set ; a non-empty sKey must be unique in the tree.
'-- Invoked       : gpcTreeView>AddRoot
'-- Args          : sKey     - optional node key (unique in the tree)
'                   vCaption - optional display caption
'-- Returns       : the new child gpcTreeNode
'----------------------------------------------------------
Public Function AddChild(Optional ByVal sKey As String, Optional ByVal vCaption As Variant) As gpcTreeNode

    On Error GoTo ErrH:

Dim oChild As gpcTreeNode

    Set oChild = New gpcTreeNode

    If Len(sKey) > 0 Then
        moTree.Nodes.Add oChild, sKey 'raises 457 on duplicate key
        oChild.Key = sKey
    Else
        moTree.Nodes.Add oChild
    End If

    If mcChildNodes Is Nothing Then Set mcChildNodes = New Collection
    mcChildNodes.Add oChild

    If Not IsMissing(vCaption) Then oChild.Caption = CStr(vCaption)
    Set oChild.Tree = moTree
    Set oChild.parentNode = Me
    oChild.Level = Me.Level + 1
    oChild.Expanded = moTree.DefaultExpanded

    Set AddChild = oChild

    Exit Function

ErrH:
    If Err.Number = 457 Then _
        Err.Raise vbObjectError + 1020, "gpcTreeNode.AddChild", _
            "A node keyed '" & sKey & "' already exists in this tree."
    fmodErrors_RaiseError Err.Number, Err.Source, "gpcTreeNode.AddChild", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Drops the child collection (back to the leaf contract) ; used for lazy (re)population
'-- Prerequisites : none
'-- Invoked       : public API
'-- Args          : none
'----------------------------------------------------------
Public Sub ClearChildNodes()
    Set mcChildNodes = Nothing
End Sub

'----------------------------------------------------------
'-- Purpose       : Checks / unchecks this node and its whole subtree. Each Checked Let
'                   notifies the tree so every visible row repaints at once. Non tri-state :
'                   no upward propagation.
'-- Prerequisites : none
'-- Invoked       : gpcTreeNodeUI>moChk_Change
'-- Args          : lChecked - the checked state (0 unchecked, -1 checked ; Boolean accepted)
'----------------------------------------------------------
Public Sub SetCheckedCascade(ByVal lChecked As Long)

Dim oChild As gpcTreeNode

    Me.Checked = lChecked
    If Not mcChildNodes Is Nothing Then
        For Each oChild In mcChildNodes
            oChild.SetCheckedCascade lChecked
        Next
    End If

End Sub

'----------------------------------------------------------
'-- Purpose       : Sorts the immediate children by Caption (ascending, text compare). One level only : callers recurse.
'-- Prerequisites : none
'-- Invoked       : gpcTreeView>SortNodeRec
'-- Args          : none
'-- Returns       : True if the order changed (kept for signature compatibility ; the app ignores it)
'----------------------------------------------------------
Public Function Sort() As Boolean

    On Error GoTo ErrH:

Dim oColl    As Collection
Dim oChild   As gpcTreeNode
Dim asCap()  As String
Dim ai()     As Long
Dim aoNodes() As gpcTreeNode
Dim i        As Long, j As Long, n As Long, lTmp As Long

    If mcChildNodes Is Nothing Then Exit Function
    n = mcChildNodes.Count
    If n <= 1 Then Exit Function

    ReDim asCap(1 To n)
    ReDim ai(1 To n)
    ReDim aoNodes(1 To n)
    '-- one pass, For Each : indexing a VBA Collection by position is O(n), so reading mcChildNodes(i) in a
    '   loop would be O(n^2), noticeable on a node with several hundred children
    i = 0
    For Each oChild In mcChildNodes
        i = i + 1
        asCap(i) = oChild.Caption
        Set aoNodes(i) = oChild
        ai(i) = i
    Next oChild

    '-- stable insertion sort on captions (n small : one node's direct children)
    For i = 2 To n
        lTmp = ai(i)
        j = i - 1
        Do While j >= 1
            If StrComp(asCap(ai(j)), asCap(lTmp), vbTextCompare) <= 0 Then Exit Do
            ai(j + 1) = ai(j)
            j = j - 1
        Loop
        ai(j + 1) = lTmp
    Next

    Set oColl = New Collection
    For i = 1 To n
        oColl.Add aoNodes(ai(i))
    Next
    Set mcChildNodes = oColl
    Sort = True

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "gpcTreeNode.Sort", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Breaks the node-side references (node->tree, parent<->child).
'                   VBA refcounts and has no cycle collector : without this, the
'                   node island keeps itself and the tree alive after NodesClear.
'-- Prerequisites : none
'-- Invoked       : gpcTreeView>NodesClear
'-- Args          : none
'----------------------------------------------------------
Friend Sub ReleaseTreeRefs()
    Set moTree = Nothing
    Set moParentNode = Nothing
    Set mcChildNodes = Nothing
End Sub



'----------------------------------------------------------
' Events (Class)
'----------------------------------------------------------

'----------------------------------------------------------
'-- Purpose       : Initializes a node : expanded by default, level -1 (the hidden-root holder ; visible roots get level 0).
'-- Prerequisites : none
'-- Args          : none
'----------------------------------------------------------
Private Sub Class_Initialize()

    #If mxDEBUG Then
    plGpcTreeNodeInstances = plGpcTreeNodeInstances + 1
    #End If
    mbExpanded = True   'tree shows fully expanded by default
    mlLevel = -1        'a bare New node is the hidden root holder : visible roots get 0

End Sub

Private Sub Class_Terminate()
    #If mxDEBUG Then
    plGpcTreeNodeInstances = plGpcTreeNodeInstances - 1
    #End If
End Sub
