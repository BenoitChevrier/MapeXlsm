VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} xdevUfDocumentation 
   Caption         =   "Developer documentation"
   ClientHeight    =   10470
   ClientLeft      =   110
   ClientTop       =   450
   ClientWidth     =   19520
   OleObjectBlob   =   "xdevUfDocumentation.frx":0000
   ShowModal       =   0   'False
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "xdevUfDocumentation"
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
' Class name    :   ufDocumentation
' Purpose       :   Developer documentation window. Three dev views switched by the
'                   sub-menu buttons :
'                     - Conception ('@d) : a 4-layer tree (moConcTree) built from the
'                       tagged sections of the Documentation module.
'                     - Workflows  ('@w) : a flat section list (lstSections).
'                     - Reference        : a live composition tree (moRefTree) of the
'                       VBProject - families / classes / sections / procedures / enums,
'                       lazily populated from xdevDocFunctions.
'                   Double-clicking a Class>Proc / bare proc / enum member in the text
'                   pane jumps to its Reference node. A unified back/forward history
'                   spans all views. (The user guide lives in a separate form.)
' Depends on    :   xdevDocFunctions, gpcTreeView, gpcTreeNode, gpcDictionary, VBIDE
'
'------------------------------------------------------------------------------


'--------------------------------------
' Events (UserForm)
'--------------------------------------
' Private UserForm_Initialize           ()                                              : caption + nav glyphs ; opens on Conception
'--------------------------------------

'--------------------------------------
' Events (Controls)
'--------------------------------------
' Private btnCollapseAll_Click          ()                                              : collapse the Reference tree to its roots
' Private btnNavBack_Click              ()                                              : history back
' Private btnNavFwd_Click               ()                                              : history forward
' Private txtContent_DblClick           (ByVal Cancel As MSForms.ReturnBoolean)         : jump to the node of the double-clicked token (proc / enum)
' Private txtContent_Enter              ()                                              : caret to the top on focus
' Private chkHideBody_Change            ()                                              : re-render the current proc
' Private btnGotoIDE_Click              ()                                              : opens the VBE on the item currently read
' Private btnRefresh_Click              ()                                              : rebuilds the current view after a source edit
'--------------------------------------

'--------------------------------------
' Events (Class objects)
'--------------------------------------
' Private moRefTree_NodeSelected        (ByVal oNode As gpcTreeNode)                    : render proc / enum ; push history
' Private moRefTree_NodeExpandChanged   (ByVal oNode As gpcTreeNode)                    : lazy-load the node's members
' Private moConcTree_NodeSelected       (ByVal oNode As gpcTreeNode)                    : render a conception section ; push history
'--------------------------------------

'--------------------------------------
' Methods
'--------------------------------------
' === Flat section viewer (Workflows) ===
' Private LoadSections                  (sTag, sModule, sCrumb)                         : load a module's tagged sections into the flat list
'
' === Token jump (double-click resolution) ===
' Private JumpToReference               (sModuleName, sProcName)                        : jump to a procedure's Reference node
' Private JumpToEnum                    (sModuleName, sEnumName)                        : jump to an enum's Reference node
'
' === Node reveal & selection (Reference) ===
' Private SelectProcNode                (sModuleName, sDisplay) As Boolean              : load owner, reveal & select the proc node
' Private RevealRefKey                  (sKey) As Boolean                               : load owner, reveal & select a proc:: / enum:: node
' Private OwnerNodeKey                  (sModule) As String                             : the node key carrying a module's members
'
' === IDE jump / live refresh ===
' Private CurrentKey                    () As String                                    : key of the item on screen (read from the view)
'
' === Back / forward history ===
' Private PushHistory                   (sKey)                                          : push a node key (truncates forward entries)
' Private GoHistory                     (newPos)                                        : navigate to a history entry (switch view + select)
' Private UpdateNavButtons              ()                                              : enable / disable the nav buttons
'
' === Reference tree : build & lazy populate ===
' Private BuildReferenceTree            ()                                              : build the family / class composition tree
' Private EnsureLoaded                  (oNode)                                         : lazy-load a node's enums + procs
' Private AddMembersWithSections        (oHost, sModule, colProcs, colEnums)            : add members grouped by section
' Private HasAnySection                 (colItems) As Boolean                           : True if any record carries a section level
' Private AddOneMember                  (oHost, sModule, sKeyPrefix, vRec, bUseSections, _
'                                                        dctSeen, dctL1, dctL2, dctL3) : add one member leaf under its section chain
' Private RenderProc                    ()                                              : render the current proc (property body / method header + body)
'
' === Conception tree : build ===
' Private BuildConceptionTree           ()                                              : build the 4-layer (couche) conception tree
'
' === String / key helpers ===
' Private KeyStartsWith                 (sKey, sPrefix) As Boolean                      : prefix test on a node key
' Private TopicNumber                   (sTopic) As String                              : the number heading a Conception topic
' Private ParentTopicNumber             (sNum, dctTopic) As String                      : the placed topic a numbered topic hangs under
' Private WordAt                        (s, lCaret0) As String                          : the identifier under the caret
'--------------------------------------


Option Explicit


'----- Class variables

'-- Reference tree
Private WithEvents moRefTree            As gpcTreeView
Attribute moRefTree.VB_VarHelpID = -1
Private mbRefTreeBuilt                  As Boolean
Private mdctRefHeaders                  As gpcDictionary    ' "module|display" -> proc header
Private mdctRefEnums                    As gpcDictionary    ' "enum::module|name" -> enum block
Private mdctPopulated                   As gpcDictionary    ' node key -> True once its members are loaded
Private mdctLoadTarget                  As gpcDictionary    ' node key -> module/class to lazy-load
Private mdctIsParent                    As gpcDictionary    ' cls:: key -> True if it has child classes
Private msCurModule                     As String           ' proc currently rendered : module / display
Private msCurDisplay                    As String

'-- Conception tree
Private WithEvents moConcTree           As gpcTreeView
Attribute moConcTree.VB_VarHelpID = -1
Private mbConcTreeBuilt                 As Boolean
Private mdctConcContent                 As gpcDictionary    ' "dsec::N" -> section content

Private WithEvents moWfTree             As gpcTreeView
Attribute moWfTree.VB_VarHelpID = -1
Private mbWfTreeBuilt                   As Boolean
Private mdctWfContent                   As gpcDictionary    ' "wsec::N" -> section content

'-- The accordion : which panel is expanded, and the band the three of them share. The band
'   is captured once at Initialize, from the designer rectangle : after the first
'   LayoutPanels that rectangle no longer exists anywhere
Private msActivePanel                   As String
Private msngBandTop                     As Single
Private msngBandLeft                    As Single
Private msngBandW                       As Single
Private msngBandH                       As Single

'-- Unified back/forward history (node keys : proc:: / enum:: / dsec:: / flat::)
Private mcolHist                        As Collection
Private mlHistPos                       As Long             ' 1-based cursor into mcolHist
Private mbNavigating                    As Boolean          ' True during back/fwd or programmatic select : no push

'-- Built once (a Const cannot call Chr$)
Private msSegSep                        As String

'----- Class Constants

'-- Node-key prefixes (the key encodes the node kind ; "::" terminated)
Private Const csKEY_PROC                As String = "proc::"     ' proc::module|display
Private Const csKEY_ENUM                As String = "enum::"     ' enum::module|enumName
Private Const csKEY_DSEC                As String = "dsec::"     ' dsec::N     (conception section)
Private Const csKEY_WSEC                As String = "wsec::"     ' wsec::N     (workflow section)
Private Const csKEY_CLS                 As String = "cls::"      ' cls::/ThisWorkbook/.../class
Private Const csKEY_MOD                 As String = "mod::"      ' mod::module (flat family)
Private Const csKEY_FAM                 As String = "fam::"      ' fam::family
Private Const csKEY_SEC                 As String = "sec::"      ' section level 1
Private Const csKEY_SUB                 As String = "sub::"      ' section level 2
Private Const csKEY_SU3                 As String = "su3::"      ' section level 3
Private Const csKEY_DCAT                As String = "dcat::"     ' conception layer (couche)
Private Const csKEY_OWN                 As String = "own::"      ' "(own members)" pis-aller
Private Const csKEY_DUMMY               As String = "dummy::"    ' lazy-load placeholder leaf

'-- Doc tags / module / families
Private Const csTAG_WORKFLOWS           As String = "w"
Private Const csTAG_CONCEPTION          As String = "d"
Private Const csMODULE_DOC              As String = "Documentation"
Private Const csFAMILY_MAP              As String = "Map model"
Private Const csROOT_TWBK               As String = "ThisWorkbook"
Private Const csCOUCHE_MISC             As String = "(hors couche)"
Private Const csCRUMB_ROOT              As String = "Developer"

'-- Property-kind display prefixes (see xdevDocFunctions.ResolveProcDisplay)
Private Const csKIND_GET                As String = "[Get]"
Private Const csKIND_LET                As String = "[Let]"
Private Const csKIND_SET                As String = "[Set]"

'-- Conception layer / topic separator, in the '@d# title
Private Const csTOPIC_SEP               As String = " / "

'-- The accordion : a collapsed panel keeps its caption and six rows of the tree
'   (gpcTreeView draws a row every 13.5 points)
Private Const csngPANEL_COLLAPSED       As Single = 97
Private Const csngPANEL_GAP             As Single = 3
Private Const csPANEL_CONC              As String = "C"
Private Const csPANEL_WF                As String = "W"
Private Const csPANEL_REF               As String = "R"

'-- ChrW code points (rendered at display time ; source stays cp1252-safe)
Private Const clNAV_FWD                 As Integer = 9654    ' right triangle (forward button)
Private Const clNAV_BACK                As Integer = 9664    ' left triangle (back button)

'-- Characters allowed inside a double-clicked token (identifiers + '.' / '>' qualifiers)
Private Const csTOKEN_CHARS             As String = _
    "ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789_.>"


'----------------------------------------------------------
'-- Purpose : Sets the caption and the nav-button glyphs, captures the band the three
'             panels share, builds the three trees and opens on Conception.
'-- Invoked : MSForms UserForm Initialize
'-- N.B     : read before anything is moved : LayoutPanels overwrites the designer rectangles
'----------------------------------------------------------
Private Sub UserForm_Initialize()

    On Error GoTo ErrH:

Dim sngBot As Single

    msSegSep = Chr$(1)
    Me.Caption = "Documentation MapeXlsm"
    btnNavBack.Caption = ChrW(clNAV_BACK)
    btnNavFwd.Caption = ChrW(clNAV_FWD)
    UpdateNavButtons

'---- the band : from the top of the tree column down to whatever ends lowest - the content
'     pane in practice, the frames themselves if the maquette ever puts them below it
    msngBandTop = fraConcTree.top
    If fraWfTree.top < msngBandTop Then msngBandTop = fraWfTree.top
    If fraTree.top < msngBandTop Then msngBandTop = fraTree.top

    sngBot = txtContent.top + txtContent.Height
    If fraConcTree.top + fraConcTree.Height > sngBot Then sngBot = fraConcTree.top + fraConcTree.Height
    If fraWfTree.top + fraWfTree.Height > sngBot Then sngBot = fraWfTree.top + fraWfTree.Height
    If fraTree.top + fraTree.Height > sngBot Then sngBot = fraTree.top + fraTree.Height

    msngBandLeft = fraConcTree.Left
    msngBandW = fraConcTree.Width
    msngBandH = sngBot - msngBandTop

    fraConcTree.Caption = "Conception"
    fraWfTree.Caption = "Workflows"
    fraTree.Caption = "Reference"

'---- the three trees are built here : the Reference one walks the whole VBProject, and the
'     user wants it ready at opening
    BuildConceptionTree
    BuildWorkflowTree
    BuildReferenceTree
    SetActivePanel csPANEL_CONC

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "xdevUfDocumentation.UserForm_Initialize", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose : Releases the three trees, so their control pools go with the form.
'-- Invoked : MSForms UserForm QueryClose
'----------------------------------------------------------
Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)

    On Error Resume Next
    If Not moRefTree Is Nothing Then
        moRefTree.NodesClear
        Set moRefTree = Nothing
    End If
    If Not moConcTree Is Nothing Then
        moConcTree.NodesClear
        Set moConcTree = Nothing
    End If
    If Not moWfTree Is Nothing Then
        moWfTree.NodesClear
        Set moWfTree = Nothing
    End If
    On Error GoTo 0

End Sub

'----------------------------------------------------------
' Controls events
'----------------------------------------------------------

'--------------------------
' View routing
'--------------------------

'----------------------------------------------------------
'-- Purpose : Collapses the tree of the panel that is expanded.
'-- Invoked : MSForms btnCollapseAll Click
'----------------------------------------------------------
Private Sub btnCollapseAll_Click()

    Select Case msActivePanel
    Case csPANEL_CONC
        If Not moConcTree Is Nothing Then moConcTree.CollapseAll
    Case csPANEL_WF
        If Not moWfTree Is Nothing Then moWfTree.CollapseAll
    Case csPANEL_REF
        If Not moRefTree Is Nothing Then moRefTree.CollapseAll
    End Select

End Sub

'----------------------------------------------------------
'-- Purpose : Clicking a panel expands it. This is the only way to reach a panel whose tree
'             is empty - the Reference one before its first build - and the way to open a
'             collapsed panel when what you want is not in its six visible rows.
'-- Invoked : MSForms fraConcTree / fraWfTree / fraTree Click
'----------------------------------------------------------
Private Sub fraConcTree_Click()
    SetActivePanel csPANEL_CONC
End Sub

Private Sub fraWfTree_Click()
    SetActivePanel csPANEL_WF
End Sub

Private Sub fraTree_Click()
    SetActivePanel csPANEL_REF
End Sub

'----------------------------------------------------------
'-- Purpose : Opens the VBE on whatever the window is showing : a procedure, an enum, a
'             tagged doc section, or - on a class / module group node - the module itself.
'-- Invoked : MSForms btnGotoIDE Click
'----------------------------------------------------------
Private Sub btnGotoIDE_Click()

Dim sKey  As String
Dim sRest As String
Dim sPrj  As String
Dim lPipe As Long
Dim bDone As Boolean

    sKey = CurrentKey()
    If Len(sKey) = 0 Then
        MsgBox "Select a procedure, an enum or a section first.", vbInformation, "Go to IDE"
        Exit Sub
    End If
    sPrj = ThisWorkbook.VBProject.Name

    If KeyStartsWith(sKey, csKEY_PROC) Then
        sRest = Mid$(sKey, Len(csKEY_PROC) + 1)
        lPipe = InStr(sRest, "|")
        bDone = xdevDocFunctions.GoToProcedureInIDE(Left$(sRest, lPipe - 1), Mid$(sRest, lPipe + 1), sPrj)

    ElseIf KeyStartsWith(sKey, csKEY_ENUM) Then
        sRest = Mid$(sKey, Len(csKEY_ENUM) + 1)
        lPipe = InStr(sRest, "|")
        bDone = xdevDocFunctions.GoToEnumInIDE(Left$(sRest, lPipe - 1), Mid$(sRest, lPipe + 1), sPrj)

    ElseIf KeyStartsWith(sKey, csKEY_DSEC) Then
        ' dsec::N : N is the section's rank in the '@d stream (BuildConceptionTree numbers them)
        bDone = xdevDocFunctions.GoToDocSectionInIDE(csTAG_CONCEPTION, csMODULE_DOC, _
                                                     CLng(Mid$(sKey, Len(csKEY_DSEC) + 1)), sPrj)

    ElseIf KeyStartsWith(sKey, csKEY_WSEC) Then
        ' wsec::N : same rule, on the '@w stream (BuildWorkflowTree numbers them)
        bDone = xdevDocFunctions.GoToDocSectionInIDE(csTAG_WORKFLOWS, csMODULE_DOC, _
                                                     CLng(Mid$(sKey, Len(csKEY_WSEC) + 1)), sPrj)

    Else
        ' a group node : only the ones that host members know which module they stand for
        If Not mdctLoadTarget Is Nothing Then
            If mdctLoadTarget.Exists(sKey) Then _
                bDone = xdevDocFunctions.GoToModuleInIDE(CStr(mdctLoadTarget(sKey)), sPrj)
        End If
    End If

    If Not bDone Then _
        MsgBox "No source line found for this item." & vbCrLf & vbCrLf & _
               "Key : " & sKey, vbInformation, "Go to IDE"

End Sub

'----------------------------------------------------------
'-- Purpose : Rebuilds the trees from the source as it stands now, then puts the selection
'             back where it was. Use it after editing code in the VBE.
'-- Invoked : MSForms btnRefresh Click
'-- N.B     : the two cheap trees are rebuilt unconditionally ; the Reference one is
'             invalidated and rebuilt only if its panel is the one on screen, as before.
'             The five Reference dictionaries are deliberately not nulled :
'             BuildReferenceTree re-creates all five, and RenderProc reads mdctRefHeaders
'             without a Nothing guard
'-- N.B     : SetActivePanel exits early on an unchanged panel, so msActivePanel is cleared
'             first to force the relayout
'----------------------------------------------------------
Private Sub btnRefresh_Click()

Dim sKey    As String
Dim sRest   As String
Dim sPanel  As String
Dim lPipe   As Long

    sKey = CurrentKey()
    sPanel = msActivePanel

    If Not moRefTree Is Nothing Then moRefTree.NodesClear
    Set moRefTree = Nothing
    mbRefTreeBuilt = False

'---- keep the rebuild out of the history
    mbNavigating = True
    BuildConceptionTree
    BuildWorkflowTree
    msActivePanel = ""
    SetActivePanel sPanel

    If Len(sKey) > 0 Then
        ' dsec::N and wsec::N are ranks : a section inserted above shifts what comes back
        If KeyStartsWith(sKey, csKEY_DSEC) Then
            moConcTree.RevealByKey sKey
        ElseIf KeyStartsWith(sKey, csKEY_WSEC) Then
            moWfTree.RevealByKey sKey
        ElseIf KeyStartsWith(sKey, csKEY_PROC) Then
            sRest = Mid$(sKey, Len(csKEY_PROC) + 1)
            lPipe = InStr(sRest, "|")
            SelectProcNode Left$(sRest, lPipe - 1), Mid$(sRest, lPipe + 1)
        ElseIf KeyStartsWith(sKey, csKEY_ENUM) Then
            RevealRefKey sKey
        End If
    End If

    mbNavigating = False

End Sub
'----------------------------------------------------------
'-- Purpose : The key of the item the window is showing right now.
'-- Invoked : Me>btnGotoIDE_Click, >btnRefresh_Click
'-- Returns : a proc:: / enum:: / dsec:: / wsec:: / group key, "" when nothing is selected
'-- N.B     : read from the active panel, not from the history - the history cursor can
'             point at an entry of another panel, and a group node is never pushed at all
'----------------------------------------------------------
Private Function CurrentKey() As String

Dim oTree As gpcTreeView

    Select Case msActivePanel
    Case csPANEL_CONC: Set oTree = moConcTree
    Case csPANEL_WF:   Set oTree = moWfTree
    Case csPANEL_REF:  Set oTree = moRefTree
    End Select

    If oTree Is Nothing Then Exit Function
    If oTree.SelectedNode Is Nothing Then Exit Function
    CurrentKey = oTree.SelectedNode.Key

End Function
'----------------------------------------------------------
'-- Purpose : Back / forward navigation through the unified history.
'-- Invoked : MSForms btnNavBack / btnNavFwd Click
'----------------------------------------------------------
Private Sub btnNavBack_Click()
    GoHistory mlHistPos - 1
End Sub

Private Sub btnNavFwd_Click()
    GoHistory mlHistPos + 1
End Sub


'--------------------------
' Content pane
'--------------------------

'----------------------------------------------------------
'-- Purpose : Double-click a token in the text pane -> jump to its Reference node.
'             Tries a procedure ref first, then an enum name / member.
'-- Invoked : MSForms txtContent DblClick
'-- Args    : Cancel - set True to swallow the default double-click when we jump
'----------------------------------------------------------
Private Sub txtContent_DblClick(ByVal Cancel As MSForms.ReturnBoolean)

Dim sToken As String
Dim vRef   As Variant

    ' SelStart counts a line break as 1 char but .Text stores vbCrLf (2) : normalise so the index lines up
    sToken = WordAt(Replace(txtContent.Text, vbCrLf, vbLf), txtContent.SelStart)
    If Len(sToken) = 0 Then Exit Sub

    vRef = xdevDocFunctions.ResolveProcRef(sToken, ThisWorkbook.VBProject.Name)
    If IsArray(vRef) Then
        Cancel = True: JumpToReference CStr(vRef(0)), CStr(vRef(1)): Exit Sub
    End If

    vRef = xdevDocFunctions.ResolveEnumRef(sToken, ThisWorkbook.VBProject.Name)
    If IsArray(vRef) Then
        Cancel = True: JumpToEnum CStr(vRef(0)), CStr(vRef(1))
    End If

End Sub

'----------------------------------------------------------
'-- Purpose : Puts the caret at the top when the text pane gains focus (not the end).
'-- Invoked : MSForms txtContent Enter
'----------------------------------------------------------
Private Sub txtContent_Enter()
    txtContent.SelStart = 0
End Sub

'----------------------------------------------------------
'-- Purpose : Re-renders the current proc when the "hide body" checkbox toggles.
'-- Invoked : MSForms chkHideBody Change
'----------------------------------------------------------
Private Sub chkHideBody_Change()
    RenderProc
End Sub


'----------------------------------------------------------
' Events (Class objects)
'----------------------------------------------------------

'----------------------------------------------------------
'-- Purpose : A Reference node was selected : expand its panel, render a proc / enum, or
'             clear on a group node. Feeds the history (unless we are mid-navigation).
'-- Invoked : gpcTreeView NodeSelected (moRefTree)
'-- Args    : oNode - the selected node
'----------------------------------------------------------
Private Sub moRefTree_NodeSelected(ByVal oNode As gpcTreeNode)

Dim sRest As String
Dim lPipe As Long

    SetActivePanel csPANEL_REF
    lblTitle.Caption = oNode.Caption

    If KeyStartsWith(oNode.Key, csKEY_PROC) Then
        sRest = Mid$(oNode.Key, Len(csKEY_PROC) + 1)
        lPipe = InStr(sRest, "|")
        msCurModule = Left$(sRest, lPipe - 1)
        msCurDisplay = Mid$(sRest, lPipe + 1)
        RenderProc
        If Not mbNavigating Then PushHistory oNode.Key

    ElseIf KeyStartsWith(oNode.Key, csKEY_ENUM) Then
        msCurModule = "": msCurDisplay = ""
        txtContent.Text = IIf(mdctRefEnums.Exists(oNode.Key), CStr(mdctRefEnums(oNode.Key)), "")
        txtContent.SelStart = 0
        If Not mbNavigating Then PushHistory oNode.Key

    Else
        msCurModule = "": msCurDisplay = ""
        txtContent.Text = ""
    End If

End Sub

'----------------------------------------------------------
'-- Purpose : Lazily loads a Reference node's members the first time it is expanded.
'-- Invoked : gpcTreeView NodeExpandChanged (moRefTree)
'----------------------------------------------------------
Private Sub moRefTree_NodeExpandChanged(ByVal oNode As gpcTreeNode)
    If oNode.Expanded Then EnsureLoaded oNode
End Sub

'----------------------------------------------------------
'-- Purpose : A Workflows node was selected : expand its panel, render the section.
'             Feeds the history (unless mid-navigation).
'-- Invoked : gpcTreeView NodeSelected (moWfTree)
'----------------------------------------------------------
Private Sub moWfTree_NodeSelected(ByVal oNode As gpcTreeNode)

    SetActivePanel csPANEL_WF
    lblTitle.Caption = oNode.Caption
    If KeyStartsWith(oNode.Key, csKEY_WSEC) Then
        txtContent.Text = PrettyTree(CStr(mdctWfContent(oNode.Key)))
        If Not mbNavigating Then PushHistory oNode.Key
    Else
        txtContent.Text = ""
    End If
    txtContent.SelStart = 0

End Sub

'----------------------------------------------------------
'-- Purpose : A Conception node was selected : expand its panel, render the section, or
'             clear on a layer node. Feeds the history (unless mid-navigation).
'-- Invoked : gpcTreeView NodeSelected (moConcTree)
'----------------------------------------------------------
Private Sub moConcTree_NodeSelected(ByVal oNode As gpcTreeNode)

    SetActivePanel csPANEL_CONC
    lblTitle.Caption = oNode.Caption
    If KeyStartsWith(oNode.Key, csKEY_DSEC) Then
        txtContent.Text = PrettyTree(CStr(mdctConcContent(oNode.Key)))
        If Not mbNavigating Then PushHistory oNode.Key
    Else
        txtContent.Text = ""
    End If
    txtContent.SelStart = 0

End Sub


'----------------------------------------------------------
' Methods
'----------------------------------------------------------

'--------------------------
' Token jump (double-click resolution)
'--------------------------

'----------------------------------------------------------
'-- Purpose : Jumps to a procedure's Reference node (selecting it if built, else renders
'             it directly) and feeds the history.
'-- Invoked : Me>txtContent_DblClick
'-- Args    : sModuleName / sProcName - resolved by xdevDocFunctions.ResolveProcRef
'----------------------------------------------------------
Private Sub JumpToReference(ByVal sModuleName As String, ByVal sProcName As String)

Dim sDisplay As String

    sDisplay = xdevDocFunctions.ResolveProcDisplay(sModuleName, sProcName, ThisWorkbook.VBProject.Name)
    If Len(sDisplay) = 0 Then sDisplay = sProcName

    If SelectProcNode(sModuleName, sDisplay) Then Exit Sub   ' moRefTree_NodeSelected pushed the key

    ' fallback : node not in the tree -> render directly and push manually
    msCurModule = sModuleName: msCurDisplay = sDisplay
    lblTitle.Caption = StripKindPrefix(sDisplay) & "  (" & sModuleName & ")"
    RenderProc
    If Not mbNavigating Then PushHistory csKEY_PROC & sModuleName & "|" & sDisplay

End Sub

'----------------------------------------------------------
'-- Purpose : Jumps to an enum's Reference node (name or one of its members).
'-- Invoked : Me>txtContent_DblClick
'-- Args    : sModuleName / sEnumName - resolved by xdevDocFunctions.ResolveEnumRef
'----------------------------------------------------------
Private Sub JumpToEnum(ByVal sModuleName As String, ByVal sEnumName As String)
    RevealRefKey csKEY_ENUM & sModuleName & "|" & sEnumName
End Sub


'--------------------------
' Node reveal & selection (Reference)
'--------------------------

'----------------------------------------------------------
'-- Purpose : Loads a proc's owner module/class then reveals & selects the proc node.
'-- Invoked : Me>btnRefresh_Click, >GoHistory, >JumpToReference
'-- Args    : sModuleName / sDisplay - the module and the proc display (with [Get] etc.)
'-- Returns : True if the node was found and selected
'----------------------------------------------------------
Private Function SelectProcNode(ByVal sModuleName As String, ByVal sDisplay As String) As Boolean

Dim oOwnerNode As gpcTreeNode
Dim oProcNode  As gpcTreeNode
Dim sOwnerKey  As String
Dim sProcKey   As String

    If moRefTree Is Nothing Or Not mbRefTreeBuilt Then Exit Function

    sOwnerKey = OwnerNodeKey(sModuleName)
    If Len(sOwnerKey) = 0 Then Exit Function

    On Error Resume Next
    Set oOwnerNode = moRefTree.Nodes(sOwnerKey)
    On Error GoTo 0
    If oOwnerNode Is Nothing Then Exit Function

    EnsureLoaded oOwnerNode                       ' build the module/class member nodes

    sProcKey = csKEY_PROC & sModuleName & "|" & sDisplay
    On Error Resume Next
    Set oProcNode = moRefTree.Nodes(sProcKey)
    On Error GoTo 0
    If oProcNode Is Nothing Then Exit Function

    SelectProcNode = moRefTree.RevealByKey(sProcKey)

End Function

'----------------------------------------------------------
'-- Purpose : Loads the owner of a proc:: / enum:: key then reveals & selects the node.
'-- Invoked : Me>btnRefresh_Click, >GoHistory, >JumpToEnum
'-- Args    : sKey - a proc:: or enum:: node key
'-- Returns : True if the node was found and selected
'----------------------------------------------------------
Private Function RevealRefKey(ByVal sKey As String) As Boolean

Dim oOwnerNode As gpcTreeNode
Dim sRest      As String
Dim sOwnerKey  As String
Dim lPipe      As Long

    If moRefTree Is Nothing Or Not mbRefTreeBuilt Then Exit Function

    sRest = Mid$(sKey, Len(csKEY_ENUM) + 1)       ' proc:: and enum:: are the same length (6)
    lPipe = InStr(sRest, "|")
    If lPipe = 0 Then Exit Function

    sOwnerKey = OwnerNodeKey(Left$(sRest, lPipe - 1))
    If Len(sOwnerKey) = 0 Then Exit Function

    On Error Resume Next
    Set oOwnerNode = moRefTree.Nodes(sOwnerKey)
    On Error GoTo 0
    If oOwnerNode Is Nothing Then Exit Function

    EnsureLoaded oOwnerNode
    RevealRefKey = moRefTree.RevealByKey(sKey)

End Function

'----------------------------------------------------------
'-- Purpose : The Reference node key that carries a module's members (map class or flat module).
'-- Invoked : Me>RevealRefKey, >SelectProcNode
'-- Args    : sModule - the module name
'-- Returns : "cls::/path" for a map-model class, "mod::module" otherwise, "" if unresolved
'----------------------------------------------------------
Private Function OwnerNodeKey(ByVal sModule As String) As String

Dim vPath      As Variant
Dim bClassified As Boolean
Dim sNote      As String
Dim sPrefix    As String
Dim lI         As Long

    If xdevDocFunctions.DocFamilyOf(sModule) <> csFAMILY_MAP Then
        OwnerNodeKey = csKEY_MOD & sModule
        Exit Function
    End If

    vPath = xdevDocFunctions.ClassHierarchyPath(sModule, ThisWorkbook.VBProject.Name, bClassified, sNote)
    If Not IsArray(vPath) Then Exit Function

    For lI = LBound(vPath) To UBound(vPath)
        sPrefix = sPrefix & "/" & CStr(vPath(lI))
    Next lI
    OwnerNodeKey = csKEY_CLS & sPrefix

End Function


'--------------------------
' Back / forward history
'--------------------------

'----------------------------------------------------------
'-- Purpose : Pushes a node key onto the history (truncating any forward entries) and
'             refreshes the nav buttons. Skips a consecutive duplicate.
'-- Invoked : Me>JumpToReference, >lstSections_Click, >moConcTree_NodeSelected,
'             >moRefTree_NodeSelected
'-- Args    : sKey - proc:: / enum:: / dsec:: / flat:: key
'----------------------------------------------------------
Private Sub PushHistory(ByVal sKey As String)
    
    If mcolHist Is Nothing Then Set mcolHist = New Collection
    If mlHistPos >= 1 And mlHistPos <= mcolHist.Count Then
        If mcolHist(mlHistPos) = sKey Then UpdateNavButtons: Exit Sub
    End If
    Do While mcolHist.Count > mlHistPos
        mcolHist.Remove mcolHist.Count
    Loop
    mcolHist.Add sKey
    mlHistPos = mcolHist.Count
    UpdateNavButtons

End Sub

'----------------------------------------------------------
'-- Purpose : Back / forward navigation through the unified history.
'-- Invoked : Me>btnNavBack_Click, >btnNavFwd_Click
'-- Args    : newPos - the 1-based position to move the cursor to
'----------------------------------------------------------
Private Sub GoHistory(ByVal newPos As Long)

Dim sKey     As String
Dim sRest    As String
Dim sModule  As String
Dim sDisplay As String
Dim lPipe    As Long

    If mcolHist Is Nothing Then Exit Sub
    If newPos < 1 Or newPos > mcolHist.Count Then Exit Sub
    mlHistPos = newPos
    sKey = mcolHist(mlHistPos)

    mbNavigating = True
    If KeyStartsWith(sKey, csKEY_PROC) Then
        SetActivePanel csPANEL_REF
        sRest = Mid$(sKey, Len(csKEY_PROC) + 1)
        lPipe = InStr(sRest, "|")
        sModule = Left$(sRest, lPipe - 1): sDisplay = Mid$(sRest, lPipe + 1)
        If Not SelectProcNode(sModule, sDisplay) Then
            msCurModule = sModule: msCurDisplay = sDisplay
            lblTitle.Caption = StripKindPrefix(sDisplay) & "  (" & sModule & ")"
            RenderProc
        End If

    ElseIf KeyStartsWith(sKey, csKEY_ENUM) Then
        SetActivePanel csPANEL_REF
        RevealRefKey sKey

    ElseIf KeyStartsWith(sKey, csKEY_DSEC) Then
        SetActivePanel csPANEL_CONC
        If Not moConcTree Is Nothing Then moConcTree.RevealByKey sKey

    ElseIf KeyStartsWith(sKey, csKEY_WSEC) Then
        SetActivePanel csPANEL_WF
        If Not moWfTree Is Nothing Then moWfTree.RevealByKey sKey
    End If
    mbNavigating = False

    UpdateNavButtons

End Sub

'----------------------------------------------------------
'-- Purpose : Enables / disables the back and forward buttons from the history cursor.
'-- Invoked : Me>GoHistory, >PushHistory, >UserForm_Initialize
'----------------------------------------------------------
Private Sub UpdateNavButtons()

Dim lCount As Long
    
    If Not mcolHist Is Nothing Then lCount = mcolHist.Count
    btnNavBack.Enabled = (mlHistPos > 1)
    btnNavFwd.Enabled = (mlHistPos < lCount)

End Sub


'--------------------------
' Reference tree - build & lazy populate
'--------------------------

'----------------------------------------------------------
'-- Purpose : Builds the Reference tree : the Map-model composition tree (eager class
'             structure, lazy members) plus a flat node per other family. Procs and enums
'             are loaded on demand when a module/class node is expanded.
'-- Invoked : Me>btnReference_Click
'----------------------------------------------------------
Private Sub BuildReferenceTree()

Dim cModules      As Collection
Dim dctPathNodes    As New gpcDictionary
Dim dctNodeByClass  As New gpcDictionary
Dim dctMapClasses   As New gpcDictionary
Dim dctMapNote      As New gpcDictionary   ' className -> classification note
Dim dctFams         As New gpcDictionary
Dim oFamMap         As gpcTreeNode
Dim oParentNode     As gpcTreeNode
Dim oCurNode        As gpcTreeNode
Dim oCn             As gpcTreeNode
Dim oFam            As gpcTreeNode
Dim oMod            As gpcTreeNode
Dim vPath           As Variant
Dim vName           As Variant
Dim bClassified     As Boolean
Dim sNote           As String
Dim sPrefix         As String
Dim sSeg            As String
Dim sParentKey      As String
Dim sFam            As String
Dim sPrj            As String
Dim lI              As Long

    Set moRefTree = New gpcTreeView
    Set moRefTree.TreeControl = fraTree
    moRefTree.NodesClear

    Set mdctRefHeaders = New gpcDictionary
    Set mdctRefEnums = New gpcDictionary
    Set mdctPopulated = New gpcDictionary
    Set mdctLoadTarget = New gpcDictionary
    Set mdctIsParent = New gpcDictionary

    sPrj = ThisWorkbook.VBProject.Name
    Set cModules = xdevDocFunctions.ListCodeModules(sPrj)

    '---- 1) Map-model : composition tree (eager structure, lazy members)
    Set oFamMap = moRefTree.AddRoot(csKEY_FAM & csFAMILY_MAP, csFAMILY_MAP): oFamMap.Expanded = False

    For Each vName In cModules
        If xdevDocFunctions.DocFamilyOf(CStr(vName)) = csFAMILY_MAP Then
            If Not dctMapClasses.Exists(CStr(vName)) Then dctMapClasses.Add CStr(vName), True
            vPath = xdevDocFunctions.ClassHierarchyPath(CStr(vName), sPrj, bClassified, sNote)
            If bClassified And Not dctMapNote.Exists(CStr(vName)) Then _
                dctMapNote.Add CStr(vName), IIf(Len(sNote) > 0, sNote, "classified")
            If IsArray(vPath) Then
                sPrefix = "": Set oParentNode = oFamMap
                For lI = LBound(vPath) To UBound(vPath)
                    sSeg = CStr(vPath(lI)): sPrefix = sPrefix & "/" & sSeg
                    If dctPathNodes.Exists(sPrefix) Then
                        Set oCurNode = dctPathNodes(sPrefix)
                    Else
                        Set oCurNode = oParentNode.AddChild(csKEY_CLS & sPrefix, sSeg): oCurNode.Expanded = False
                        dctPathNodes.Add sPrefix, oCurNode
                        If Not dctNodeByClass.Exists(sSeg) Then dctNodeByClass.Add sSeg, oCurNode
                    End If
                    If lI > LBound(vPath) Then
                        sParentKey = csKEY_CLS & Left$(sPrefix, InStrRev(sPrefix, "/") - 1)
                        If Not mdctIsParent.Exists(sParentKey) Then mdctIsParent.Add sParentKey, True
                    End If
                    Set oParentNode = oCurNode
                Next lI
            End If
        End If
    Next vName

    ' lazy targets + dummy leaves for map classes, and the ThisWorkbook root
    For Each vName In dctMapClasses.Keys
        If dctNodeByClass.Exists(CStr(vName)) Then
            Set oCn = dctNodeByClass(CStr(vName))
            If dctMapNote.Exists(CStr(vName)) Then oCn.Caption = oCn.Caption & " (" & CStr(dctMapNote(CStr(vName))) & ")"
            If Not mdctLoadTarget.Exists(oCn.Key) Then mdctLoadTarget.Add oCn.Key, CStr(vName)
            If Not mdctIsParent.Exists(oCn.Key) Then oCn.AddChild csKEY_DUMMY & oCn.Key, "..."
        End If
    Next vName
    If dctNodeByClass.Exists(csROOT_TWBK) Then
        Set oCn = dctNodeByClass(csROOT_TWBK)
        If Not mdctLoadTarget.Exists(oCn.Key) Then mdctLoadTarget.Add oCn.Key, csROOT_TWBK
        If Not mdctIsParent.Exists(oCn.Key) Then oCn.AddChild csKEY_DUMMY & oCn.Key, "..."
    End If

    '---- 2) Other families : flat
    For Each vName In cModules
        sFam = xdevDocFunctions.DocFamilyOf(CStr(vName))
        If sFam <> csFAMILY_MAP Then
            If Not dctFams.Exists(sFam) Then
                Set oFam = moRefTree.AddRoot(csKEY_FAM & sFam, sFam): oFam.Expanded = False: dctFams.Add sFam, oFam
            End If
            Set oMod = dctFams(sFam).AddChild(csKEY_MOD & CStr(vName), CStr(vName)): oMod.Expanded = False
            oMod.AddChild csKEY_DUMMY & CStr(vName), "..."
            mdctLoadTarget.Add oMod.Key, CStr(vName)
        End If
    Next vName

    moRefTree.SortAll               ' families / classes only ; sections & members stay source-ordered (lazy)
    moRefTree.Refresh
    mbRefTreeBuilt = True

End Sub

'----------------------------------------------------------
'-- Purpose : Builds the Workflows tree from the '@w sections of the Documentation module :
'             family roots, then one node per section, sub-entries nested by number.
'-- Invoked : Me>UserForm_Initialize, >btnRefresh_Click
'-- N.B     : unlike the conception layers, the families are discovered in stream order -
'             '@w numbers them itself, so a new family appears without touching this code
'-- N.B     : wsec::N is the section's rank in the '@w stream, which is what
'             GoToDocSectionInIDE takes. A section inserted above shifts every rank below
'----------------------------------------------------------
Private Sub BuildWorkflowTree()

Dim dctFam      As New gpcDictionary
Dim dctTopic    As New gpcDictionary
Dim cSecs       As Collection
Dim oMisc       As gpcTreeNode
Dim oFam        As gpcTreeNode
Dim oHost       As gpcTreeNode
Dim oTopic      As gpcTreeNode
Dim vRec        As Variant
Dim sTitle      As String
Dim sFam        As String
Dim sTopic      As String
Dim sNum        As String
Dim sParentNum  As String
Dim lK          As Long
Dim lSep        As Long

    If Not moWfTree Is Nothing Then
        moWfTree.NodesClear
        Set moWfTree.TreeControl = Nothing
    End If
    Set moWfTree = New gpcTreeView
    Set moWfTree.TreeControl = fraWfTree
    moWfTree.NodesClear
    Set mdctWfContent = New gpcDictionary

    On Error Resume Next                 ' the tag is still empty or absent (WIP)
    Set cSecs = xdevDocFunctions.ParseDocSections(csTAG_WORKFLOWS, ThisWorkbook.VBProject.Name, csMODULE_DOC)
    On Error GoTo 0

    If Not cSecs Is Nothing Then
        For lK = 1 To cSecs.Count
            vRec = cSecs(lK)
            sTitle = CStr(vRec(0))
            mdctWfContent.Add csKEY_WSEC & lK, CStr(vRec(1))

            lSep = InStr(sTitle, csTOPIC_SEP)
            If lSep > 0 Then
                sFam = Trim$(Left$(sTitle, lSep - 1))
                sTopic = Trim$(Mid$(sTitle, lSep + Len(csTOPIC_SEP)))
            Else
                sFam = ""
                sTopic = sTitle
            End If

            If Len(sFam) > 0 Then
                If Not dctFam.Exists(sFam) Then
                    Set oFam = moWfTree.AddRoot(csKEY_DCAT & sFam, sFam)
                    oFam.Expanded = True
                    dctFam.Add sFam, oFam
                End If
                Set oHost = dctFam(sFam)
            Else
                If oMisc Is Nothing Then _
                    Set oMisc = moWfTree.AddRoot(csKEY_DCAT & csCOUCHE_MISC, csCOUCHE_MISC)
                Set oHost = oMisc
            End If

            '-- a sub-entry hangs under the topic whose number prefixes its own
            sNum = TopicNumber(sTopic)
            sParentNum = ParentTopicNumber(sNum, dctTopic)
            If Len(sParentNum) > 0 Then Set oHost = dctTopic(sParentNum)
            Set oTopic = oHost.AddChild(csKEY_WSEC & lK, sTopic)
            If Len(sNum) > 0 Then
                If Not dctTopic.Exists(sNum) Then dctTopic.Add sNum, oTopic
            End If
        Next lK
    End If

    moWfTree.Refresh
    mbWfTreeBuilt = True

End Sub

'----------------------------------------------------------
'-- Purpose : Populates a module/class node with its enums and procedures the first time
'             it is expanded (parents host them under a "(own members)" pis-aller).
'-- Invoked : Me>moRefTree_NodeExpandChanged, >RevealRefKey, >SelectProcNode
'-- Args    : oNode - the module/class node being loaded
'----------------------------------------------------------
Private Sub EnsureLoaded(ByVal oNode As gpcTreeNode)

Dim oHost    As gpcTreeNode
Dim cProcs As Collection
Dim cEnums As Collection
Dim sModule  As String
Dim sPrj     As String

    If Not mdctLoadTarget.Exists(oNode.Key) Then Exit Sub
    If mdctPopulated.Exists(oNode.Key) Then Exit Sub
    mdctPopulated.Add oNode.Key, True

    sModule = CStr(mdctLoadTarget(oNode.Key))

    If KeyStartsWith(oNode.Key, csKEY_CLS) And mdctIsParent.Exists(oNode.Key) Then
        Set oHost = oNode.AddChild(csKEY_OWN & oNode.Key, "(own members)"): oHost.Expanded = False   ' pis-aller
    Else
        oNode.ClearChildNodes                        ' drop the dummy
        Set oHost = oNode
    End If

    sPrj = ThisWorkbook.VBProject.Name
    On Error Resume Next
    Set cProcs = xdevDocFunctions.ListProceduresWithHeaders(sModule, sPrj)
    Set cEnums = xdevDocFunctions.ListEnumsWithSections(sModule, sPrj)
    On Error GoTo 0
    If cProcs Is Nothing Then Set cProcs = New Collection
    If cEnums Is Nothing Then Set cEnums = New Collection

    AddMembersWithSections oHost, sModule, cProcs, cEnums

End Sub

'----------------------------------------------------------
'-- Purpose : Adds a module's enums (first) then procs under the host, grouped by their
'             section context (up to 3 nested section levels). One shared set of section
'             dictionaries so enums and procs land under the same section nodes.
'-- Invoked : Me>EnsureLoaded
'-- Args    : oHost - the host node ; sModule ; cProcs / cEnums - Array(display, body, L1, L2, L3)
'----------------------------------------------------------
Private Sub AddMembersWithSections(ByVal oHost As gpcTreeNode, ByVal sModule As String, _
                                   ByVal cProcs As Collection, ByVal cEnums As Collection)

Dim dctSeen      As New gpcDictionary
Dim dctL1        As New gpcDictionary, dctL2 As New gpcDictionary, dctL3 As New gpcDictionary
Dim bUseSections As Boolean
Dim vRec         As Variant

    bUseSections = HasAnySection(cEnums) Or HasAnySection(cProcs)

    For Each vRec In cEnums
        AddOneMember oHost, sModule, csKEY_ENUM, vRec, bUseSections, dctSeen, dctL1, dctL2, dctL3
    Next vRec
    For Each vRec In cProcs
        AddOneMember oHost, sModule, csKEY_PROC, vRec, bUseSections, dctSeen, dctL1, dctL2, dctL3
    Next vRec

    moRefTree.Refresh

End Sub

'----------------------------------------------------------
'-- Purpose : True if any record in the collection carries a non-empty section level.
'-- Invoked : Me>AddMembersWithSections
'----------------------------------------------------------
Private Function HasAnySection(ByVal cItems As Collection) As Boolean

Dim vRec As Variant
    
    For Each vRec In cItems
        If Len(CStr(vRec(2))) > 0 Or Len(CStr(vRec(3))) > 0 Or Len(CStr(vRec(4))) > 0 Then _
            HasAnySection = True: Exit Function
    Next vRec

End Function

'----------------------------------------------------------
'-- Purpose : Adds one member leaf (proc / enum) under its section chain, creating the
'             section nodes on demand, and caches its content (header or enum block).
'-- Invoked : Me>AddMembersWithSections
'-- Args    : oHost ; sModule ; sKeyPrefix (proc:: / enum::) ; vRec ; bUseSections ;
'             dctSeen and the three section-level dictionaries (shared across members)
'----------------------------------------------------------
Private Sub AddOneMember(ByVal oHost As gpcTreeNode, ByVal sModule As String, ByVal sKeyPrefix As String, _
                         ByVal vRec As Variant, ByVal bUseSections As Boolean, _
                         ByVal dctSeen As gpcDictionary, ByVal dctL1 As gpcDictionary, _
                         ByVal dctL2 As gpcDictionary, ByVal dctL3 As gpcDictionary)

Dim oParent  As gpcTreeNode
Dim oNode    As gpcTreeNode
Dim sBodyKey As String
Dim sNodeKey As String
Dim sHostKey As String
Dim sSec1    As String, sSec2 As String, sSec3 As String
Dim sK1      As String, sK2 As String, sK3 As String, sBase As String

    sBodyKey = sModule & "|" & CStr(vRec(0))
    sNodeKey = sKeyPrefix & sBodyKey
    If dctSeen.Exists(sNodeKey) Then Exit Sub
    dctSeen.Add sNodeKey, True

    sHostKey = oHost.Key
    If Not bUseSections Then
        Set oParent = oHost
    Else
        sSec1 = CStr(vRec(2)): If Len(sSec1) = 0 Then sSec1 = "(general)"
        sK1 = sHostKey & msSegSep & sSec1
        If Not dctL1.Exists(sK1) Then Set oNode = oHost.AddChild(csKEY_SEC & sK1, sSec1): oNode.Expanded = False: dctL1.Add sK1, oNode
        Set oParent = dctL1(sK1)
        sSec2 = CStr(vRec(3))
        If Len(sSec2) > 0 Then
            sK2 = sK1 & msSegSep & sSec2
            If Not dctL2.Exists(sK2) Then Set oNode = oParent.AddChild(csKEY_SUB & sK2, sSec2): oNode.Expanded = False: dctL2.Add sK2, oNode
            Set oParent = dctL2(sK2)
        End If
        sSec3 = CStr(vRec(4))
        If Len(sSec3) > 0 Then
            sBase = IIf(Len(sSec2) > 0, sK2, sK1): sK3 = sBase & msSegSep & sSec3
            If Not dctL3.Exists(sK3) Then Set oNode = oParent.AddChild(csKEY_SU3 & sK3, sSec3): oNode.Expanded = False: dctL3.Add sK3, oNode
            Set oParent = dctL3(sK3)
        End If
    End If

    oParent.AddChild sNodeKey, CStr(vRec(0))
    If sKeyPrefix = csKEY_ENUM Then
        If Not mdctRefEnums.Exists(sNodeKey) Then mdctRefEnums.Add sNodeKey, CStr(vRec(1))
    Else
        If Not mdctRefHeaders.Exists(sBodyKey) Then mdctRefHeaders.Add sBodyKey, CStr(vRec(1))
    End If

End Sub

'----------------------------------------------------------
'-- Purpose : Renders the currently-selected proc (msCurModule / msCurDisplay) into the
'             text pane : a property shows its body ; a method shows its header, plus the
'             body unless chkHideBody is ticked.
'-- Invoked : Me>chkHideBody_Change, >GoHistory, >JumpToReference, >moRefTree_NodeSelected
'----------------------------------------------------------
Private Sub RenderProc()

Dim sPrj As String
Dim sHeader As String, sBodyKey As String

    If Len(msCurModule) = 0 Then Exit Sub
    
    sPrj = ThisWorkbook.VBProject.Name

    If xdevDocFunctions.IsProperty(msCurDisplay) Then
        txtContent.Text = xdevDocFunctions.GetProcedureBody(msCurModule, msCurDisplay, sPrj)
    Else
        sBodyKey = msCurModule & "|" & msCurDisplay
        If mdctRefHeaders.Exists(sBodyKey) Then
            sHeader = CStr(mdctRefHeaders(sBodyKey))
        Else
            sHeader = xdevDocFunctions.GetProcedureHeader(msCurModule, msCurDisplay, sPrj)
        End If
        If chkHideBody.Value Then
            txtContent.Text = sHeader
        Else
            txtContent.Text = sHeader & vbCrLf & vbCrLf & xdevDocFunctions.GetProcedureBody(msCurModule, msCurDisplay, sPrj)
        End If
    End If
    txtContent.SelStart = 0

End Sub


'--------------------------
' Conception tree - build
'--------------------------

'----------------------------------------------------------
'-- Purpose : Builds the Conception tree : four fixed layer roots (couches), each holding
'             the '@d sections whose title is "Layer / Topic". Non-matching titles fall
'             under a "(hors couche)" root. Rebuilt on every entry (cheap, live parse).
'-- Invoked : Me>btnConception_Click
'----------------------------------------------------------
Private Sub BuildConceptionTree()

Dim vCouches    As Variant
Dim dctCouche   As New gpcDictionary
Dim cSecs       As Collection
Dim oMisc       As gpcTreeNode
Dim oLayer      As gpcTreeNode
Dim oHost       As gpcTreeNode
Dim oTopic      As gpcTreeNode
Dim dctTopic    As New gpcDictionary
Dim vRec        As Variant
Dim sTitle      As String
Dim sNum        As String
Dim sParentNum  As String
Dim sCouche     As String
Dim sTopic      As String
Dim lCat        As Long
Dim lK          As Long
Dim lSep        As Long

    If Not moConcTree Is Nothing Then
        moConcTree.NodesClear
        Set moConcTree.TreeControl = Nothing
    End If
    Set moConcTree = New gpcTreeView
    Set moConcTree.TreeControl = fraConcTree
    moConcTree.NodesClear
    Set mdctConcContent = New gpcDictionary

    vCouches = Array("1. Logical structures", "2. Physical structures", "3. Dynamics", "4. Transversal")
    For lCat = LBound(vCouches) To UBound(vCouches)
        Set oLayer = moConcTree.AddRoot(csKEY_DCAT & CStr(vCouches(lCat)), CStr(vCouches(lCat)))
        oLayer.Expanded = True
        dctCouche.Add CStr(vCouches(lCat)), oLayer
    Next lCat

    On Error Resume Next
    Set cSecs = xdevDocFunctions.ParseDocSections(csTAG_CONCEPTION, ThisWorkbook.VBProject.Name, csMODULE_DOC)
    On Error GoTo 0

    If Not cSecs Is Nothing Then
        For lK = 1 To cSecs.Count
            vRec = cSecs(lK)
            sTitle = CStr(vRec(0))
            mdctConcContent.Add csKEY_DSEC & lK, CStr(vRec(1))
            lSep = InStr(sTitle, csTOPIC_SEP)
            If lSep > 0 Then
                sCouche = Trim$(Left$(sTitle, lSep - 1)): sTopic = Trim$(Mid$(sTitle, lSep + Len(csTOPIC_SEP)))
            Else
                sCouche = "": sTopic = sTitle
            End If
            If Len(sCouche) > 0 And dctCouche.Exists(sCouche) Then
                Set oHost = dctCouche(sCouche)
            Else
                If oMisc Is Nothing Then Set oMisc = moConcTree.AddRoot(csKEY_DCAT & csCOUCHE_MISC, csCOUCHE_MISC): oMisc.Expanded = True
                Set oHost = oMisc
            End If
            '-- a sub-entry hangs under the topic whose number prefixes its own (1.041 under 1.04)
            sNum = TopicNumber(sTopic)
            sParentNum = ParentTopicNumber(sNum, dctTopic)
            If Len(sParentNum) > 0 Then Set oHost = dctTopic(sParentNum)
            Set oTopic = oHost.AddChild(csKEY_DSEC & lK, sTopic)
            If Len(sNum) > 0 Then
                If Not dctTopic.Exists(sNum) Then dctTopic.Add sNum, oTopic
            End If
        Next lK
    End If

    moConcTree.Refresh
    mbConcTreeBuilt = True

End Sub


'--------------------------
' String / key helpers
'--------------------------

'----------------------------------------------------------
'-- Purpose : True if sKey begins with sPrefix (length taken from the prefix).
'-- Invoked : Me>btnGotoIDE_Click, >btnRefresh_Click, >EnsureLoaded, >GoHistory,
'             >moConcTree_NodeSelected, >moRefTree_NodeSelected
'----------------------------------------------------------
Private Function KeyStartsWith(ByVal sKey As String, ByVal sPrefix As String) As Boolean
    KeyStartsWith = (Left$(sKey, Len(sPrefix)) = sPrefix)
End Function

'----------------------------------------------------------
'-- Purpose : The number heading a Conception topic ("1.041 Use of ..." -> "1.041").
'-- Invoked : Me>BuildConceptionTree
'-- Args    : sTopic - the topic part of a '@d# title
'-- Returns : "" when the topic does not start with <digits>.<digits>
'----------------------------------------------------------
Private Function TopicNumber(ByVal sTopic As String) As String

Dim sToken As String
Dim lDot   As Long

    sToken = Split(sTopic & " ", " ")(0)
    lDot = InStr(sToken, ".")
    If lDot < 2 Or lDot = Len(sToken) Then Exit Function
    If Left$(sToken, lDot - 1) Like "*[!0-9]*" Then Exit Function
    If Mid$(sToken, lDot + 1) Like "*[!0-9]*" Then Exit Function
    TopicNumber = sToken

End Function

'----------------------------------------------------------
'-- Purpose : The topic a numbered topic hangs under : the longest number already placed that
'             prefixes its own and keeps two decimals - the top-entry form, so "1.1" never
'             parents "1.15" ("1.0412" -> "1.041", else "1.04").
'-- Invoked : Me>BuildConceptionTree
'-- Args    : sNum     - the topic's number ("" -> "")
'             dctTopic - number -> node of the topics placed so far
'-- Returns : the parent's number, "" for a top entry
'-- N.B     : placed so far : a sub-entry written before its parent in the stream stays a top entry
'----------------------------------------------------------
Private Function ParentTopicNumber(ByVal sNum As String, ByVal dctTopic As gpcDictionary) As String

Dim sPrefix As String

    If Len(sNum) = 0 Then Exit Function
    sPrefix = Left$(sNum, Len(sNum) - 1)
    Do While Len(sPrefix) - InStr(sPrefix, ".") >= 2
        If dctTopic.Exists(sPrefix) Then ParentTopicNumber = sPrefix: Exit Function
        sPrefix = Left$(sPrefix, Len(sPrefix) - 1)
    Loop

End Function

'----------------------------------------------------------
'-- Purpose : The identifier under the caret (letters / digits / _ and '.' '>' qualifiers),
'             trimmed of any leading / trailing '.' or '>'.
'-- Invoked : Me>txtContent_DblClick
'-- Args    : s - the text ; lCaret0 - the 0-based caret position (SelStart)
'-- Returns : the token, or "" if the caret is not on one
'----------------------------------------------------------
Private Function WordAt(ByVal s As String, ByVal lCaret0 As Long) As String

Dim lN As Long, lK As Long, la As Long, lB As Long

    lN = Len(s)
    If lN = 0 Then Exit Function
    lK = lCaret0 + 1 ' SelStart is 0-based ; Mid$ is 1-based
    If lK < 1 Then lK = 1
    If lK > lN Then lK = lN
    If InStr(csTOKEN_CHARS, Mid$(s, lK, 1)) = 0 And lK > 1 Then lK = lK - 1   ' caret often trails the word
    If InStr(csTOKEN_CHARS, Mid$(s, lK, 1)) = 0 Then Exit Function

    la = lK
    Do While la > 1
        If InStr(csTOKEN_CHARS, Mid$(s, la - 1, 1)) = 0 Then Exit Do
        la = la - 1
    Loop
    lB = lK
    Do While lB < lN
        If InStr(csTOKEN_CHARS, Mid$(s, lB + 1, 1)) = 0 Then Exit Do
        lB = lB + 1
    Loop

    WordAt = Mid$(s, la, lB - la + 1)
    Do While Len(WordAt) > 0 And InStr(".>", Right$(WordAt, 1)) > 0: WordAt = Left$(WordAt, Len(WordAt) - 1): Loop
    Do While Len(WordAt) > 0 And InStr(".>", Left$(WordAt, 1)) > 0: WordAt = Mid$(WordAt, 2): Loop

End Function

'----------------------------------------------------------
'-- Purpose : Expands one panel and shrinks the other two, the order Conception /
'             Workflows / Reference staying fixed from top to bottom.
'-- Invoked : Me>UserForm_Initialize, >GoHistory, >btnRefresh_Click, the three frame Click
'             handlers and the three NodeSelected handlers
'-- Args    : sPanel - csPANEL_CONC / csPANEL_WF / csPANEL_REF
'-- N.B     : exits on an unchanged panel, so clicking node after node in one tree costs
'             nothing. btnRefresh_Click clears msActivePanel to force the relayout
'-- N.B     : the Reference tree is built here on first expansion : it walks the whole
'             VBProject, and the window must open at once
'----------------------------------------------------------
Private Sub SetActivePanel(ByVal sPanel As String)

    On Error GoTo ErrH:
    
    If msActivePanel = sPanel Then Exit Sub
    msActivePanel = sPanel
    If sPanel = csPANEL_REF And Not mbRefTreeBuilt Then BuildReferenceTree
    LayoutPanels

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "xdevUfDocumentation.SetActivePanel", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose : Places the three panels in the shared band, restores their captions and
'             refreshes the trees, so each one re-reads the height it was just given.
'-- Invoked : Me>SetActivePanel
'-- N.B     : the captions are set here, not at Initialize : gpcTreeView>TreeControl clears
'             the host frame's caption on purpose - it treats the frame as a bare canvas -
'             so every Build*Tree wipes them. LayoutPanels is the one point every build path
'             goes through. They are set before the refreshes, a caption taking room off
'             InsideHeight, which is what the trees measure themselves against
'-- N.B     : the collapsed height is a wish, not a constant : when three collapsed panels
'             would not fit in the band, it shrinks so the active one keeps half of it
'-- N.B     : the three frames are placed one by one, not through an array : putting MSForms
'             controls in a Variant array goes through a Let assignment, which can store a
'             default property instead of the reference
'----------------------------------------------------------
Private Sub LayoutPanels()

    On Error GoTo ErrH:

Dim sngTop          As Single
Dim sngActiveH      As Single
Dim sngCollapsedH   As Single

    sngCollapsedH = csngPANEL_COLLAPSED
    If 3 * sngCollapsedH + 2 * csngPANEL_GAP > msngBandH Then _
        sngCollapsedH = (msngBandH - 2 * csngPANEL_GAP) / 4

    sngActiveH = msngBandH - 2 * (sngCollapsedH + csngPANEL_GAP)
    If sngActiveH < sngCollapsedH Then sngActiveH = sngCollapsedH

    sngTop = msngBandTop
    PlacePanel fraConcTree, (msActivePanel = csPANEL_CONC), sngTop, sngActiveH, sngCollapsedH
    PlacePanel fraWfTree, (msActivePanel = csPANEL_WF), sngTop, sngActiveH, sngCollapsedH
    PlacePanel fraTree, (msActivePanel = csPANEL_REF), sngTop, sngActiveH, sngCollapsedH

    fraConcTree.Caption = "Conception"
    fraWfTree.Caption = "Workflows"
    fraTree.Caption = "Reference"

    If Not moConcTree Is Nothing Then moConcTree.Refresh
    If Not moWfTree Is Nothing Then moWfTree.Refresh
    If Not moRefTree Is Nothing Then moRefTree.Refresh

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "xdevUfDocumentation.LayoutPanels", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose : Places one panel of the accordion and advances the running top.
'-- Invoked : Me>LayoutPanels
'-- Args    : oFrame       - the panel ; bExpanded - True when it is the active one
'             sngTop       - the running top, advanced past this panel and its gap
'             sngActiveH   - the height an expanded panel takes
'             sngCollapsedH - the height a shrunken one takes, adjusted to the band
'----------------------------------------------------------
Private Sub PlacePanel(ByRef oFrame As MSForms.Frame, _
                       ByVal bExpanded As Boolean, _
                       ByRef sngTop As Single, _
                       ByVal sngActiveH As Single, _
                       ByVal sngCollapsedH As Single)

    On Error GoTo ErrH:

    With oFrame
        .Visible = True
        .Left = msngBandLeft
        .Width = msngBandW
        .top = sngTop
        If bExpanded Then .Height = sngActiveH Else .Height = sngCollapsedH
        sngTop = sngTop + .Height + csngPANEL_GAP
    End With

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "xdevUfDocumentation.PlacePanel", Err.Description, Erl

End Sub

