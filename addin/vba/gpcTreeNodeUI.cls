VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "gpcTreeNodeUI"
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
' Class name    :   gpcTreeNodeUI
' Hierarchy     :   gpcTreeView > gpcTreeNodeUI
' Purpose       :   the native MSForms controls of one tree row (expander, checkbox,
'                   caption) and their events. Bridges UI -> model : a click writes the
'                   model, the model notifies back through gpcTreeView.
'                   A row is a recycled slot : its controls are created once and bound to
'                   a different node at every render. See the N.B. on Create for why they
'                   are never destroyed.
' Depends on    :   gpcTreeView, gpcTreeNode, MSForms
' Controls      :   moExp (expander Label) / moChk (Checkbox) / moLbl (caption Label), all WithEvents
'
'------------------------------------------------------------------------------


'--------------------------------------
' Properties
'--------------------------------------
' RowTop                                Single                              Read-Only   : Y of the row, used to scroll it into view
' Node                                  gpcTreeNode                         Read-Only   : the node currently bound, Nothing when the slot is spare
'--------------------------------------

'--------------------------------------
' Methods
'--------------------------------------
' Friend  Create                        (ByVal oTree As gpcTreeView, _
'                                        ByVal oHost As MSForms.Frame, _
'                                        ByVal bWithCheckBox As Boolean, _
'                                        ByVal bTriState As Boolean, _
'                                        ByVal sSeq As String)                          : creates the slot's controls, once
' Friend  Bind                          (ByVal oNode As gpcTreeNode, _
'                                        ByVal sngX As Single, _
'                                        ByVal sngY As Single)                          : puts a node on the slot (position, caption, glyph, check)
' Friend  Unbind                        ()                                              : hides the slot, spare until the next render
' Friend  SyncCheck                     ()                                              : model -> UI : reflects Checked on the checkbox
' Friend  ShowSelected                  (ByVal bSelected As Boolean)                    : sets the selection visual on the caption
' Private SetVisible                    (ByVal oCtl As MSForms.Control, _
'                                        ByVal bVisible As Boolean)                     : write-if-changed guard on Visible
' Private ChkValueFromState             (ByVal lChecked As Long) As Variant             : model check state -> MSForms checkbox Value
'--------------------------------------

'--------------------------------------
' Events (Controls)
'--------------------------------------
' Private moChk_Change                  ()                                              : checkbox toggled -> advances our cycle, cascades
' Private moExp_Click                   ()                                              : expander clicked -> toggles Expanded, refreshes
' Private moLbl_Click                   ()                                              : caption clicked -> selects the node
' Private moLbl_DblClick                (ByVal Cancel As MSForms.ReturnBoolean)         : caption double-clicked -> toggles Expanded (branch)
'--------------------------------------

Option Explicit

Private WithEvents moExp As MSForms.Label
Attribute moExp.VB_VarHelpID = -1
Private WithEvents moChk As MSForms.Checkbox
Attribute moChk.VB_VarHelpID = -1
Private WithEvents moLbl As MSForms.Label
Attribute moLbl.VB_VarHelpID = -1

Private moTree      As gpcTreeView
Private moHost      As MSForms.Frame
Private moNode      As gpcTreeNode
Private mbSyncing   As Boolean       'reentrance guard : programmatic .Value changes fire Change too
Private mbTriState  As Boolean
Private mbWithChk   As Boolean

'-- declared, never inherited : a control created at run time takes the font of its host, and nothing
'   in the designer warns that a wider one truncates the tree. The row metrics are calibrated for
'   Segoe UI 8,5 or a font as narrow
Private Const csTREE_FONT               As String = "Segoe UI"
Private Const csngTREE_FONTSIZE         As Single = 8.5
'-- the caption's boldness is written as a weight, never through Font.Bold : on these runtime labels,
'   Font.Bold = False reads back True and draws bold, where Weight = 400 takes
Private Const clTREE_WEIGHT_NORMAL      As Long = 400
Private Const clTREE_WEIGHT_BOLD        As Long = 700
Private Const csngTREE_LBLHEIGHT        As Single = 11.5   'a 8,5 pt line, inside csngROW_H
'-- the expander keeps Tahoma 8 : MSForms labels have no vertical alignment, the glyph is drawn from
'   the top, and a font whose line box is taller pushes it up and clips it
Private Const csTREE_EXPFONT            As String = "Tahoma"
Private Const csngTREE_EXPFONTSIZE      As Single = 8
'-- vertical offsets inside a row, declared so the three centres can be kept level
Private Const csngTREE_EXPTOP           As Single = 2
Private Const csngTREE_CHKTOP           As Single = 0.75
Private Const csngTREE_LBLTOP           As Single = 1      'centred for a height of 11,5 pt

'-- the box is the glyph itself, not a border around a text : the label can be as tall as the line it
'   draws, and nothing is clipped. Code points, not literals : the source stays cp1252-safe
Private Const clTREE_EXP_CLOSED         As Long = 8862     'squared plus
Private Const clTREE_EXP_OPEN           As Long = 8863     'squared minus
Private Const csngTREE_EXPHEIGHT        As Single = 11.5


'----------------------------------------------------------
' Properties
'----------------------------------------------------------

''''''''''''''
'RowTop
''''''''''''''
Friend Property Get RowTop() As Single 'Y (top) of this row in the host frame - used to scroll it into view
    If Not moLbl Is Nothing Then RowTop = moLbl.top - 1.5
End Property

''''''''''''''
'Node : Nothing on a spare slot
''''''''''''''
Friend Property Get Node() As gpcTreeNode
    Set Node = moNode
End Property


'----------------------------------------------------------
'-- Purpose       : Creates the slot's controls in the host frame. Called once per slot.
'-- Prerequisites : none
'-- Invoked       : gpcTreeView>PoolSlot
'-- Args          : oTree         - the owning tree
'                   oHost         - the host Frame
'                   bWithCheckBox - whether the tree shows checkboxes (fixed for its life)
'                   bTriState     - tri-state checkboxes
'                   sSeq          - the slot number (control-name suffix)
'-- N.B           : the expander is created for every slot, visible or not : a slot serves a branch on one
'                   render and a leaf on the next, and MSForms refuses to have the control that is
'                   dispatching an event destroyed or hidden. Creating it once and rebinding it avoids
'                   that case
'-- N.B           : the fonts are declared here, never inherited from the host (see csTREE_FONT)
'----------------------------------------------------------
Friend Sub Create( _
    ByVal oTree As gpcTreeView, _
    ByVal oHost As MSForms.Frame, _
    ByVal bWithCheckBox As Boolean, _
    ByVal bTriState As Boolean, _
    ByVal sSeq As String)

    On Error GoTo ErrH:

    Set moTree = oTree
    Set moHost = oHost
    mbTriState = bTriState
    mbWithChk = bWithCheckBox

    '-- expander
    Set moExp = oHost.Controls.Add("Forms.Label.1", "mxTvExp" & sSeq, True)
    With moExp
        .Font.Name = csTREE_EXPFONT: .Font.Size = csngTREE_EXPFONTSIZE
        .Caption = ChrW(clTREE_EXP_CLOSED)
        .Width = 9: .Height = csngTREE_EXPHEIGHT
        .TextAlign = fmTextAlignCenter
        .BackStyle = fmBackStyleTransparent
        .BorderStyle = fmBorderStyleNone
        .Visible = False
    End With

    '-- checkbox : native MSForms box, no caption
    If bWithCheckBox Then
        Set moChk = oHost.Controls.Add("Forms.CheckBox.1", "mxTvChk" & sSeq, True)
        With moChk
            .Font.Name = csTREE_FONT: .Font.Size = csngTREE_FONTSIZE
            .Caption = vbNullString
            .Width = 12: .Height = 12
            .BackStyle = fmBackStyleTransparent
            .TripleState = bTriState
            .Visible = False
        End With
    End If

    '-- caption
    Set moLbl = oHost.Controls.Add("Forms.Label.1", "mxTvCap" & sSeq, True)
    With moLbl
        .Font.Name = csTREE_FONT: .Font.Size = csngTREE_FONTSIZE
        .WordWrap = False
        .Height = csngTREE_LBLHEIGHT
        .BackStyle = fmBackStyleTransparent
        .Visible = False
    End With

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "gpcTreeNodeUI.Create", Err.Description, Erl

End Sub
'----------------------------------------------------------
'-- Purpose       : Puts a node on this slot : position, caption, expander glyph, check box.
'-- Prerequisites : Create called
'-- Invoked       : gpcTreeView>RenderWindow
'-- Args          : oNode      - the node the row now shows
'                   sngX, sngY - the top-left position of the row
'-- N.B           : every property is written only when it changes. That is not just thrift :
'                   toggling a node never moves that node's own row, so the slot that fired
'                   the event is rebound to the same node at the same place, and the only
'                   property that really changes is the expander glyph - which MSForms accepts
'                   from inside the event, where a Visible or a Top would be refused
'----------------------------------------------------------
Friend Sub Bind(ByVal oNode As gpcTreeNode, ByVal sngX As Single, ByVal sngY As Single)

    On Error GoTo ErrH:

Dim sCaption As String
Dim sngLblX  As Single
Dim lWeight  As Long

    Set moNode = oNode

    '-- expander : branch nodes only
    sCaption = ChrW(IIf(oNode.Expanded, clTREE_EXP_OPEN, clTREE_EXP_CLOSED))
    With moExp
        If .Left <> sngX Then .Left = sngX
        If .top <> sngY + csngTREE_EXPTOP Then .top = sngY + csngTREE_EXPTOP
        If .Caption <> sCaption Then .Caption = sCaption
    End With
    SetVisible moExp, Not oNode.ChildNodes Is Nothing

    '-- checkbox
    If mbWithChk Then
        With moChk
            If .Left <> sngX + 11 Then .Left = sngX + 11
            If .top <> sngY + csngTREE_CHKTOP Then .top = sngY + csngTREE_CHKTOP
        End With
        SyncCheck
        SetVisible moChk, True
    End If

    '-- caption
    sngLblX = sngX + 11 + IIf(mbWithChk, 14, 0)
    With moLbl
        If .Left <> sngLblX Then .Left = sngLblX
        If .top <> sngY + csngTREE_LBLTOP Then .top = sngY + csngTREE_LBLTOP
        If .Width <> moHost.InsideWidth - sngLblX - 2 Then .Width = moHost.InsideWidth - sngLblX - 2
        If .Caption <> oNode.Caption Then .Caption = oNode.Caption
        lWeight = IIf(oNode.Bold, clTREE_WEIGHT_BOLD, clTREE_WEIGHT_NORMAL)
        If .Font.Weight <> lWeight Then .Font.Weight = lWeight
    End With
    SetVisible moLbl, True
    
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "gpcTreeNodeUI.Bind", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Hides the slot and lets go of its node : spare until the next render.
'-- Prerequisites : Create called
'-- Invoked       : gpcTreeView>RenderWindow
'-- Args          : none
'----------------------------------------------------------
Friend Sub Unbind()

    On Error GoTo ErrH:

    Set moNode = Nothing
    SetVisible moExp, False
    If mbWithChk Then SetVisible moChk, False
    SetVisible moLbl, False

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "gpcTreeNodeUI.Unbind", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Write-if-changed guard on Visible.
'-- Prerequisites : none
'-- Invoked       : Me>Bind, >Unbind
'-- Args          : oCtl     - the control
'                   bVisible - the wanted state
'-- N.B           : MSForms raises E_UNEXPECTED when Visible is written on the control that is dispatching
'                   its own event : Visible is written only on a real change, and the row that fired the
'                   event is visible before and after
'----------------------------------------------------------
Private Sub SetVisible(ByVal oCtl As MSForms.control, ByVal bVisible As Boolean)
    If oCtl Is Nothing Then Exit Sub
    If oCtl.Visible <> bVisible Then oCtl.Visible = bVisible
End Sub

'----------------------------------------------------------
'-- Purpose       : Model -> UI : reflects Checked on the checkbox control (guarded
'                   against Change reentrance).
'-- Prerequisites : none
'-- Invoked       : Me>Bind, >moChk_Change ; gpcTreeView>RepaintNode
'-- Args          : none
'----------------------------------------------------------
Friend Sub SyncCheck()
    If moChk Is Nothing Then Exit Sub
    If moNode Is Nothing Then Exit Sub
    mbSyncing = True
    moChk.Value = ChkValueFromState(moNode.Checked)
    mbSyncing = False
End Sub

'----------------------------------------------------------
'-- Purpose       : Model check state -> MSForms checkbox Value (Null renders the grey box)
'-- Prerequisites : Null is only ever produced for greyed, which only exists on tri-state
'                   trees - so a plain checkbox never receives it
'-- Invoked       : Me>SyncCheck
'-- Args          : lChecked - the ceFCT_TRNODE_CHCKMDES value
'----------------------------------------------------------
Private Function ChkValueFromState(ByVal lChecked As Long) As Variant
    Select Case lChecked
        Case peFCT_TRNODE_CHCKMDE_CHECKED: ChkValueFromState = True
        Case peFCT_TRNODE_CHCKMDE_GREYED:  ChkValueFromState = Null
        Case Else:            ChkValueFromState = False
    End Select
End Function

'----------------------------------------------------------
'-- Purpose       : Sets the selection visual (highlight) on the caption label.
'-- Prerequisites : none
'-- Invoked       : gpcTreeView>RenderWindow, >SelectNodeUI
'-- Args          : bSelected - True to highlight, False to clear
'----------------------------------------------------------
Friend Sub ShowSelected(ByVal bSelected As Boolean)
    If moLbl Is Nothing Then Exit Sub
    If bSelected Then
        If moLbl.BackStyle <> fmBackStyleOpaque Then moLbl.BackStyle = fmBackStyleOpaque
        moLbl.BackColor = &H8000000D          'highlight
        moLbl.ForeColor = &H8000000E          'highlight text
    Else
        If moLbl.BackStyle <> fmBackStyleTransparent Then moLbl.BackStyle = fmBackStyleTransparent
        moLbl.ForeColor = &H80000008          'window text
    End If
End Sub


'----------------------------------------------------------
' Controls events
'----------------------------------------------------------

Private Sub moChk_Change()
    On Error GoTo ErrH:
    If mbSyncing Then Exit Sub
    If moNode Is Nothing Then Exit Sub
    '-- MSForms is not a reliable state holder here : its own TripleState cycle runs unchecked -> greyed ->
    '   checked, and Click does not fire on the Null transition, hence Change. The control's Value is
    '   ignored : each user click advances our own cycle from the model state - unchecked -> checked -> greyed
    '   (neighbour, tri-state trees only) -> unchecked - and SyncCheck shows it. Checked and unchecked cascade
    '   to the subtree ; greyed is local, a neighbour is one drawn shape
    Select Case moNode.Checked
        Case peFCT_TRNODE_CHCKMDE_UNCHECKED
            moNode.SetCheckedCascade peFCT_TRNODE_CHCKMDE_CHECKED
        Case peFCT_TRNODE_CHCKMDE_CHECKED
            If mbTriState Then
                moNode.Checked = peFCT_TRNODE_CHCKMDE_GREYED
            Else
                moNode.SetCheckedCascade peFCT_TRNODE_CHCKMDE_UNCHECKED
            End If
        Case Else
            moNode.SetCheckedCascade peFCT_TRNODE_CHCKMDE_UNCHECKED
    End Select
    SyncCheck
    If Not moTree Is Nothing Then moTree.NotifyCheckChanged moNode
    Exit Sub
ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "gpcTreeNodeUI.moChk_Change", Err.Description, Erl
End Sub

'----------------------------------------------------------
'-- Purpose       : Expander clicked : toggles Expanded and refreshes the tree.
'-- Prerequisites : none
'-- Invoked       : MSForms Label Click (WithEvents)
'-- Args          : none
'-- N.B           : the glyph is written here, before the tree re-renders. A control may
'                   relabel itself from inside its own event ; the render then finds the
'                   caption already right and writes nothing
'----------------------------------------------------------
Private Sub moExp_Click()
    On Error GoTo ErrH:
    If moNode Is Nothing Then Exit Sub
    moNode.Expanded = Not moNode.Expanded
    moExp.Caption = IIf(moNode.Expanded, "-", "+")
    moTree.NotifyExpandChanged moNode
    moTree.RefreshFromUI
    Exit Sub
ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "gpcTreeNodeUI.moExp_Click", Err.Description, Erl
End Sub

'----------------------------------------------------------
'-- Purpose       : Caption clicked : selects this node in the tree.
'-- Prerequisites : none
'-- Invoked       : MSForms Label Click (WithEvents)
'-- Args          : none
'----------------------------------------------------------
Private Sub moLbl_Click()
    On Error GoTo ErrH:
    If moNode Is Nothing Then Exit Sub
    moTree.SelectNodeUI Me
    Exit Sub
ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "gpcTreeNodeUI.moLbl_Click", Err.Description, Erl
End Sub

'----------------------------------------------------------
'-- Purpose       : Caption double-clicked : toggles Expanded on a branch node.
'-- Prerequisites : none
'-- Invoked       : MSForms Label DblClick (WithEvents)
'-- Args          : Cancel - [in/out] MSForms cancel flag (unused)
'----------------------------------------------------------
Private Sub moLbl_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    On Error GoTo ErrH:
    If moNode Is Nothing Then Exit Sub
    If Not moNode.ChildNodes Is Nothing Then
        moNode.Expanded = Not moNode.Expanded
        If Not moExp Is Nothing Then moExp.Caption = IIf(moNode.Expanded, "-", "+")
        moTree.NotifyExpandChanged moNode
        moTree.RefreshFromUI
    End If
    Exit Sub
ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "gpcTreeNodeUI.moLbl_DblClick", Err.Description, Erl
End Sub


'----------------------------------------------------------
' Events (Class)
'----------------------------------------------------------

Private Sub Class_Initialize()
    #If mxDEBUG Then
    plGpcTreeNodeUIInstances = plGpcTreeNodeUIInstances + 1
    #End If
End Sub

Private Sub Class_Terminate()
    #If mxDEBUG Then
    plGpcTreeNodeUIInstances = plGpcTreeNodeUIInstances - 1
    #End If
End Sub
