VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} ufUserDocumentation 
   Caption         =   "Documentation utilisateur"
   ClientHeight    =   8430.001
   ClientLeft      =   110
   ClientTop       =   450
   ClientWidth     =   13410
   OleObjectBlob   =   "ufUserDocumentation.frx":0000
   ShowModal       =   0   'False
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "ufUserDocumentation"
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
' Class name    :   ufUserDocumentation
' Purpose       :   End-user documentation window. Reads a structured worksheet
'                   (codename 'UserDoc') - no VBIDE - and builds an outline tree by
'                   Level, with Title/Body columns per UI language (T<LCID> / B<LCID>).
'                   Body markup is rendered by fmodDocumentationRender.PrettyTree.
' Depends on    :   gpcTreeView, gpcTreeNode, gpcDictionary, fmodDocumentationRender,
'                   mxMaps>MapsLocalizer (current UI language)
'
'------------------------------------------------------------------------------

'--------------------------------------
' Events (UserForm)
'--------------------------------------
' Private UserForm_Initialize           ()                                              : uf initialization : builds the documentation tree
' Private UserForm_QueryClose           (Cancel As Integer, CloseMode As Integer)       : uf closing : clears and releases the tree
'--------------------------------------

'--------------------------------------
' Events (Controls)
'--------------------------------------
' Private moDocTree_NodeSelected        (ByVal oNode As gpcTreeNode)                    : tree node selected : shows its title and body
'--------------------------------------

'--------------------------------------
' Methods
'--------------------------------------
' Public  ShowChapter                   (ByVal sNodeID As String)                       : opens the window on one chapter, over a modal form
' Private BuildUserDocTree              ()                                              : reads the DocU sheet (no VBIDE) and builds the outline tree for the current interface language
' Private PrettyUserTree                (ByVal sText As String) As String               : ASCII B-tree tokens ( |--> `--> |==> `==> | ) + ~emphasis~ -> Unicode, at display time (source
' Private RenderEmphasis                (ByVal sText As String) As String               : renders paired "~...~" spans as playing-triangle emphasis marks (an unpaired "~" is left as-is
' Private HasCloser                     (ByVal sText As String, _
'                                        ByVal lFromPos As Long, _
'                                        ByVal sCloser As String) As Boolean            : True if sCloser occurs before the next line break, from lFromPos on
' Private ParentForLevel                (ByRef oByLvl() As gpcTreeNode, _
'                                        ByVal lLvl As Long) As gpcTreeNode             : the nearest ancestor already built for a given level
'--------------------------------------

Option Explicit

'---- Class variables
Private WithEvents moDocTree            As gpcTreeView
Attribute moDocTree.VB_VarHelpID = -1
Private mdctDocBody                     As gpcDictionary   ' "doc::NodeID" -> body

'----- Class constants
Private Const csDOCU_CODENAME           As String = "UserDoc"
Private Const csKEY_DOC                 As String = "doc::"
'-- UserDoc column headers : "Title_<LCID>" / "Body_<LCID>" (LCID = 1036 FR, 1033 en, ...)
Private Const csCOL_TITLE               As String = "Title_"
Private Const csCOL_BODY                As String = "Body_"
Private Const csDOC_FALLBACKLANG        As String = "1033"     'read when the interface language has no documentation
'-- Box-drawing / emphasis code points (rendered at display time)
Private Const clBOX_TEE                 As Long = 9500
Private Const clBOX_DASH                As Long = 9472
Private Const clBOX_ELL                 As Long = 9492
Private Const clBOX_PIPE                As Long = 9474
Private Const clBOX_PLAY                As Long = 9654
Private Const clEMPH_OPEN               As Long = 9658
Private Const clEMPH_CLOSE              As Long = 9668


'----------------------------------------------------------
' Events (UserForm)
'----------------------------------------------------------

Private Sub UserForm_Initialize()
  
    On Error GoTo ErrH:
  
    Me.Caption = "MapeXlsm - documentation"
    BuildUserDocTree

    Exit Sub
ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, Me.Name & ".UserForm_Initialize", Err.Description, Erl

End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)

    On Error Resume Next
    If Not moDocTree Is Nothing Then
        moDocTree.NodesClear
        Set moDocTree = Nothing
    End If
    On Error GoTo 0

End Sub


'----------------------------------------------------------
' Controls events
'----------------------------------------------------------

Private Sub moDocTree_NodeSelected(ByVal oNode As gpcTreeNode)
    
    On Error GoTo ErrH:
    
    lblTitle.Caption = oNode.Caption
    If mdctDocBody.Exists(oNode.Key) Then
        txtContent.Text = PrettyUserTree(CStr(mdctDocBody(oNode.Key)))
    Else
        txtContent.Text = ""
    End If
    txtContent.SelStart = 0

    Exit Sub
ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, Me.Name & ".moDocTree_NodeSelected", Err.Description, Erl

End Sub


'----------------------------------------------------------
' Methods
'----------------------------------------------------------

'----------------------------------------------------------
'-- Purpose       : Opens the documentation on one chapter, from the help button of a modal form
'-- Prerequisites : none
'-- Invoked       : ufSvgImportWizard>CmdBtn_ShwHelp_Click ; ufSourceGeoreferencing>CmdBtn_ShwHelp_Click
'-- Args          : sNodeID - the chapter, as the NodeID column of UserDoc writes it
'-- N.B           : shown modally : a modeless form cannot show while a modal one is displayed (#401).
'                   A window already open beside the work is hidden first, then shown again modally
'----------------------------------------------------------
Public Sub ShowChapter(ByVal sNodeID As String)

    On Error GoTo ErrH:

    If Not moDocTree.RevealByKey(csKEY_DOC & sNodeID) Then _
        Err.Raise peERR_ERRHDL_CODENBR_DOCCHAPTERNOTFOUND, "ufUserDocumentation.ShowChapter", _
            "Chapter '" & sNodeID & "' not found in the user documentation."

    If Me.Visible Then Me.Hide
    Me.Show vbModal

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "ufUserDocumentation.ShowChapter", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Reads the DocU sheet (no VBIDE) and builds the outline tree for the current
'                   interface language
'-- Prerequisites : none
'-- Invoked       : Me>UserForm_Initialize
'-- Args          : none
'-- N.B           : an entry whose parent level is missing is promoted to a root
'----------------------------------------------------------
Private Sub BuildUserDocTree()

Dim av As Variant
Dim lRows As Long
Dim lColT As Long, lColB As Long
Dim oByLvl(1 To 3) As gpcTreeNode, oNode As gpcTreeNode, oParent As gpcTreeNode
Dim sID As String, sKey As String
Dim r As Long, lLvl As Long

    On Error GoTo ErrH:

    Set moDocTree = New gpcTreeView
    Set moDocTree.TreeControl = fraDocTree
    moDocTree.NodesClear
    Set mdctDocBody = New gpcDictionary

    Dim ws As Worksheet, DocSheet As Worksheet
    For Each ws In ThisWorkbook.Worksheets
        If ws.CodeName = csDOCU_CODENAME Then Set DocSheet = ws: Exit For
    Next
    If DocSheet Is Nothing Then Err.Raise peERR_ERRHDL_CODENBR_DOCSHEETNOTFOUND, "ufUserDocumentation.DocSheet", _
        "User-doc sheet (codename '" & csDOCU_CODENAME & "') not found in the add-in."

    av = DocSheet.UsedRange.Value
    If Not IsArray(av) Then Exit Sub
    
    lRows = UBound(av, 1)
    If lRows < 2 Then Exit Sub
    
    Dim c As Long, h As String, lFirstT As Long, lFirstB As Long
    Dim lFallbackT As Long, lFallbackB As Long
    Dim sLang As String
    sLang = CStr(ThisWorkbook.Maps.MapsLocalizer.Language)
    For c = 1 To UBound(av, 2)
        h = Trim$(CStr(av(1, c)))
        If StrComp(h, csCOL_TITLE & sLang, vbTextCompare) = 0 Then lColT = c
        If StrComp(h, csCOL_BODY & sLang, vbTextCompare) = 0 Then lColB = c
        If StrComp(h, csCOL_TITLE & csDOC_FALLBACKLANG, vbTextCompare) = 0 Then lFallbackT = c
        If StrComp(h, csCOL_BODY & csDOC_FALLBACKLANG, vbTextCompare) = 0 Then lFallbackB = c
        If lFirstT = 0 And StrComp(Left$(h, Len(csCOL_TITLE)), csCOL_TITLE, vbTextCompare) = 0 Then lFirstT = c
        If lFirstB = 0 And StrComp(Left$(h, Len(csCOL_BODY)), csCOL_BODY, vbTextCompare) = 0 Then lFirstB = c
    Next c
    '-- an interface language with no documentation reads the English one, then the first one ;
    '   title and body always come from the same language
    If lColT = 0 Or lColB = 0 Then
        If lFallbackT > 0 And lFallbackB > 0 Then
            lColT = lFallbackT
            lColB = lFallbackB
        Else
            lColT = lFirstT
            lColB = lFirstB
        End If
    End If
    If lColT = 0 Or lColB = 0 Then Exit Sub

    For r = 2 To lRows
        sID = Trim$(CStr(av(r, 2)))
        If Len(sID) > 0 Then
            lLvl = CLng(Val(av(r, 1))): If lLvl < 1 Then lLvl = 1
            If lLvl > 3 Then lLvl = 3
            sKey = csKEY_DOC & sID
            If Not mdctDocBody.Exists(sKey) Then mdctDocBody.Add sKey, CStr(av(r, lColB))

            If lLvl = 1 Then
                Set oNode = moDocTree.AddRoot(sKey, CStr(av(r, lColT)))
            Else
                Set oParent = ParentForLevel(oByLvl, lLvl)
                If oParent Is Nothing Then
                    Set oNode = moDocTree.AddRoot(sKey, CStr(av(r, lColT)))   ' malformed outline : promote
                Else
                    Set oNode = oParent.AddChild(sKey, CStr(av(r, lColT)))
                End If
            End If
            oNode.Expanded = True
            Set oByLvl(lLvl) = oNode
            If lLvl < 3 Then Set oByLvl(3) = Nothing
            If lLvl < 2 Then Set oByLvl(2) = Nothing
        End If
    Next r

    moDocTree.Refresh

    Exit Sub
ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, Me.Name & ".BuildUserDocTree", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : ASCII B-tree tokens ( |--> `--> |==> `==> | ) + ~emphasis~ -> Unicode,
'                   at display time (source files stay cp1252-safe).
'-- Prerequisites : none
'-- Invoked       : Me>moDocTree_NodeSelected
'-- Args          : sText - the raw markup
'-- Returns       : the rendered text
'----------------------------------------------------------
Private Function PrettyUserTree(ByVal sText As String) As String
    sText = Replace(sText, "|==>", ChrW(clBOX_TEE) & ChrW(clBOX_DASH) & ChrW(clBOX_PLAY) & " ")
    sText = Replace(sText, "`==>", ChrW(clBOX_ELL) & ChrW(clBOX_DASH) & ChrW(clBOX_PLAY) & " ")
    sText = Replace(sText, "|-->", ChrW(clBOX_TEE) & ChrW(clBOX_DASH) & ChrW(clBOX_DASH) & " ")
    sText = Replace(sText, "`-->", ChrW(clBOX_ELL) & ChrW(clBOX_DASH) & ChrW(clBOX_DASH) & " ")
    sText = Replace(sText, "|", ChrW(clBOX_PIPE))
    PrettyUserTree = RenderEmphasis(sText)
End Function

'----------------------------------------------------------
'-- Purpose       : Renders paired "~...~" spans as playing-triangle emphasis marks
'                   (an unpaired "~" is left as-is ; the pair must be on one line).
'-- Prerequisites : none
'-- Invoked       : Me>PrettyUserTree
'-- Args          : sText - the text to scan
'-- Returns       : the text with emphasis marks
'----------------------------------------------------------
Private Function RenderEmphasis(ByVal sText As String) As String

    Dim sOut As String, sChar As String, bInEmph As Boolean, lI As Long, lN As Long
    
    lN = Len(sText)
    For lI = 1 To lN
        sChar = Mid$(sText, lI, 1)
        If sChar = "~" Then
            If Not bInEmph Then
                If HasCloser(sText, lI + 1, "~") Then
                    bInEmph = True: sOut = sOut & ChrW(clEMPH_OPEN)
                Else
                    sOut = sOut & sChar
                End If
            Else
                bInEmph = False: sOut = sOut & ChrW(clEMPH_CLOSE)
            End If
        Else
            sOut = sOut & sChar
        End If
    Next lI
    RenderEmphasis = sOut

End Function

'----------------------------------------------------------
'-- Purpose       : True if sCloser occurs before the next line break, from lFromPos on.
'-- Prerequisites : none
'-- Invoked       : Me>RenderEmphasis
'-- Args          : sText - the text ; lFromPos - start position ; sCloser - the closing char
'-- Returns       : True if a closer is found on this line
'----------------------------------------------------------
Private Function HasCloser( _
    ByVal sText As String, _
    ByVal lFromPos As Long, _
    ByVal sCloser As String) As Boolean

Dim lJ As Long, sChar As String
    
    For lJ = lFromPos To Len(sText)
        sChar = Mid$(sText, lJ, 1)
        If sChar = vbCr Or sChar = vbLf Then Exit Function
        If sChar = sCloser Then HasCloser = True: Exit Function
    Next lJ

End Function

'----------------------------------------------------------
'-- Purpose       : The nearest ancestor already built for a given level - robust to skipped levels
'-- Prerequisites : none
'-- Invoked       : Me>BuildUserDocTree
'-- Args          : oByLvl - the last node built at each level
'                   lLvl   - the level
'-- Returns       : the parent node, or Nothing
'----------------------------------------------------------
Private Function ParentForLevel(ByRef oByLvl() As gpcTreeNode, ByVal lLvl As Long) As gpcTreeNode
    
    On Error GoTo ErrH:
    
    Dim k As Long
    For k = lLvl - 1 To 1 Step -1
        If Not oByLvl(k) Is Nothing Then Set ParentForLevel = oByLvl(k): Exit Function
    Next

    Exit Function
ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, Me.Name & ".ParentForLevel", Err.Description, Erl

End Function

