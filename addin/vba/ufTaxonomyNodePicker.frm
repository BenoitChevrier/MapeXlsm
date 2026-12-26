VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} ufTaxonomyNodePicker 
   Caption         =   "ufTaxonomyNodePicker"
   ClientHeight    =   8440.001
   ClientLeft      =   110
   ClientTop       =   450
   ClientWidth     =   6980
   OleObjectBlob   =   "ufTaxonomyNodePicker.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "ufTaxonomyNodePicker"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False






'******************************************************************************
' MapeXlsm project - (c) B. Chevrier
' SPDX-License-Identifier: LicenseRef-MapeXlsm-1.0
' Licensed under the MapeXlsm License 1.0
' https://mapexlsm.fr/licence
' Third-party notices : see the NOTICE file
'******************************************************************************

'------------------------------------------------------------------------------
'
' Class name    : ufTaxonomyNodePicker
' Purpose       : picks the maps-catalogue node the selected groups of a groups matrix are filed
'                 under : the taxonomy tree, collapsed.
'                 It hides when the choice is made : its caller reads it, then unloads (mxMapsGroupsListSheet>PickGroupsTaxonomyNode)
' Depends on    : gpcTreeView, gpcTreeNode, mxMaps, mxMapsLocalizer, mxMapsTaxonomySheet
'
'------------------------------------------------------------------------------


'--------------------------------------
' Properties
'--------------------------------------
' UfI18nID                              peI18N_CONTAINER_NAMES              Read Only   : uf as peI18N_CONTAINER_NAME
' InitialNode                           String                              Write Only  : the node the groups are filed under ; "" = none
' Confirmed                             Boolean                             Read Only   : True when the user filed or cleared ; False when they cancelled
' ChosenNode                            String                              Read Only   : the node chosen ; "" = clear the filing
'--------------------------------------

'--------------------------------------
' Events (UserForm)
'--------------------------------------
' Private UserForm_Activate             ()                                              : localizes, builds the tree once, shows the current node
' Private UserForm_QueryClose           (Cancel As Integer, CloseMode As Integer)       : the cross hides, cancelled ; an unload tears the tree down
'--------------------------------------

'--------------------------------------
' Events (Controls)
'--------------------------------------
' Private coTxonmyTrvw_NodeSelected     (ByVal oNode As gpcTreeNode)                    : a node chosen (the root is none)
' Private CmdBtn_PickNod_Click          ()                                              : files under the chosen node
' Private CmdBtn_ClrNode_Click          ()                                              : clears the filing
' Private CmdBtn_CnclPck_Click          ()                                              : cancels
'--------------------------------------

'--------------------------------------
' Methods
'--------------------------------------
' Private ShowNode                      (ByVal sKey As String, ByVal sNode As String)   : the read-out line
'--------------------------------------

Option Explicit

'----- Class variables
Private WithEvents coTxonmyTrvw         As gpcTreeView
Attribute coTxonmyTrvw.VB_VarHelpID = -1
Private csInitialNode                   As String       'the node the groups are filed under
Private csChosenNode                    As String       'the node chosen in the tree
Private cbConfirmed                     As Boolean      'filed or cleared, not cancelled
Private cbTreeBuilt                     As Boolean      'Activate may run twice : the tree is built once

'----- Class constants
Private Const ciTAXO_PICKERDEPTH        As Integer = 4  'class -> country : the sheet's full depth (4 blocks)


'----------------------------------------------------------
' Properties
'----------------------------------------------------------

Public Property Get UfI18nID() As peI18N_CONTAINER_NAMES
    UfI18nID = peI18N_CONTAINER_NAME_UFTAXONOMYPICKER
End Property

Public Property Let InitialNode(ByVal sInitialNode As String)
    csInitialNode = Trim$(sInitialNode)
End Property

Public Property Get Confirmed() As Boolean
    Confirmed = cbConfirmed
End Property

Public Property Get ChosenNode() As String
    ChosenNode = csChosenNode
End Property


'----------------------------------------------------------
' Events (UserForm)
'----------------------------------------------------------

Private Sub UserForm_Activate()

    On Error GoTo ErrH:

    If cbTreeBuilt Then Exit Sub

    ThisWorkbook.Maps.MapsLocalizer.LocalizeForm Me

'---- The tree, collapsed ; the current node is shown in the read-out
    Set coTxonmyTrvw = New gpcTreeView
    With coTxonmyTrvw
        Set .TreeControl = Me.FrameC_TaxoTrv
        Call .NodesClear
        .CheckBoxes(bTriState:=False) = False
    End With
    ThisWorkbook.Maps.MapsTaxonomySheet.FillTaxonomyTree coTxonmyTrvw, ciTAXO_PICKERDEPTH
    cbTreeBuilt = True

    If Len(csInitialNode) > 0 Then
        ShowNode "UFM_UFTXNPCK_MSG_TEXT_CURRENTNODE", csInitialNode
    Else
        Me.CLabel_ChsnNod.Caption = ThisWorkbook.Maps.MapsLocalizer.GetText("UFM_UFTXNPCK_MSG_TEXT_NOCURRENTNODE")
    End If
    Me.CmdBtn_PickNod.Enabled = False

    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, Me.Name & ".UserForm_Activate", Err.Description, Erl

End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)

'---- The cross only hides, cancelled : the caller reads, then unloads
    If CloseMode = vbFormControlMenu Then
        Cancel = True
        cbConfirmed = False
        Me.Hide
        Exit Sub
    End If

'---- The caller's unload : the tree is torn down while its controls are still alive - each
'     gpcTreeNodeUI holds three WithEvents MSForms sinks, and unhooking them after Unload crashes
'     Excel (the lesson of ufAddNewMapSource)
    On Error Resume Next
    If Not coTxonmyTrvw Is Nothing Then
        coTxonmyTrvw.TerminateTree
        Set coTxonmyTrvw = Nothing
    End If
    On Error GoTo 0

End Sub


'----------------------------------------------------------
' Events (Controls)
'----------------------------------------------------------

Private Sub coTxonmyTrvw_NodeSelected(ByVal oNode As gpcTreeNode)

    On Error GoTo ErrH:

'---- The synthetic root is no node : nothing to file under
    If oNode.Key = ThisWorkbook.Maps.MapsTaxonomySheet.RootNodeID Then
        csChosenNode = vbNullString
        Me.CmdBtn_PickNod.Enabled = False
    Else
        csChosenNode = oNode.Key
        ShowNode "UFM_UFTXNPCK_MSG_TEXT_CHOSENNODE", csChosenNode
        Me.CmdBtn_PickNod.Enabled = True
    End If

    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, Me.Name & ".coTxonmyTrvw_NodeSelected", Err.Description, Erl

End Sub

Private Sub CmdBtn_PickNod_Click()
    cbConfirmed = True
    Me.Hide
End Sub

Private Sub CmdBtn_ClrNode_Click()
    cbConfirmed = True
    csChosenNode = vbNullString
    Me.Hide
End Sub

Private Sub CmdBtn_CnclPck_Click()
    cbConfirmed = False
    Me.Hide
End Sub


'----------------------------------------------------------
' Methods
'----------------------------------------------------------

'----------------------------------------------------------
'-- Purpose       : The read-out line : a template naming a node, its label and its ID
'-- Prerequisites : none
'-- Invoked       : Me>UserForm_Activate, >coTxonmyTrvw_NodeSelected
'-- Args          : sKey  - the template's key ({1} the label, {2} the ID)
'                   sNode - the node
'----------------------------------------------------------
Private Sub ShowNode(ByVal sKey As String, ByVal sNode As String)

    On Error GoTo ErrH:

    With ThisWorkbook.Maps
        Me.CLabel_ChsnNod.Caption = .MapsLocalizer.GetTextWith(sKey, .MapsTaxonomySheet.GetNodeLabel(sNode), sNode)
    End With

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, Me.Name & ".ShowNode", Err.Description, Erl

End Sub
