VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} ufProgressBar 
   Caption         =   "En cours"
   ClientHeight    =   5270
   ClientLeft      =   50
   ClientTop       =   340
   ClientWidth     =   7930
   OleObjectBlob   =   "ufProgressBar.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "ufProgressBar"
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
' Class name    : ufProgressBar
' Purpose       : shows a progressbar
'
'------------------------------------------------------------------------------


'--------------------------------------
' Properties
'--------------------------------------
' MessageCount                          Integer                             Read-Only   : count of messages added to the list
'--------------------------------------

'--------------------------------------
' Methods
'--------------------------------------
' Public  SetUfAppearanceOnLoading      (Optional ByVal bDisplayMessagesList As Boolean = True, _
'                                        Optional ByVal bWithCustomCaption As Boolean = False, _
'                                        Optional ByVal sFormCaption As String)         : sets the bar's appearance at load
' Public  UpdateProgressBar             (ByVal iProgression As Single)                  : updates the bar to a fraction (0..1)
' Public  AddMessage                    (ByVal sMssg As String, _
'                                        Optional ByVal bDfltFormat As Boolean = True)  : appends a message line to the list
' Public  FormatMessage                 (Optional ByVal lMsgNmbr As Long, _
'                                        Optional ByVal bOk As Boolean = True, _
'                                        Optional ByVal vColor As Variant = vbBlack)    : formats a message (tick / cross, color)
' Public  UpdateLastMessage             (ByVal sMssg As String)                         : rewrites the last message added, instead of appending a new line
'--------------------------------------

'--------------------------------------
' Events (UserForm)
'--------------------------------------
' Private UserForm_Activate             ()                                              : uf activation : records the operation sheet
' Private UserForm_QueryClose           (Cancel As Integer, CloseMode As Integer)       : uf closing : refuses the window's X while not closable
' Private UserForm_Terminate            ()                                              : uf termination : forgets the operation sheet
'--------------------------------------

Option Explicit

'----- Class variables
Private clMsgsCount         As Long
Private clScrlBrHeight      As Long
Private moLastMessageLabel  As MSForms.Label
Private clMsgsSuppressed    As Long
Private cbClosable          As Boolean

'----- Class constants
Private Const csLABELTICK   As String = "LabelC_Tick"
Private Const csLABELTEXT   As String = "LabelC_Text"
Private Const clMSGS_MAX    As Long = 200 ' cap on displayed messages


'----------------------------------------------------------
' Properties
'----------------------------------------------------------
Public Property Get MessageCount() As Long
    MessageCount = clMsgsCount
End Property


'----------------------------------------------------------
' Events (UserForm)
'----------------------------------------------------------

Private Sub UserForm_Activate()

'---- The progress bar is the marker of a running long operation. Recording the sheet here
'     rather than at the five .Show vbModeless callers keeps the pairing in one place
    Set ThisWorkbook.Maps.OperationSheet = ActiveSheet

End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)

'---- Blocks the window's X : the bar belongs to the operation, not to the user. Only
'     vbFormControlMenu is refused - Unload from code carries vbFormCode, and Excel shutting
'     down carries vbAppWindows / vbAppTaskManager, which must never be blocked

    If CloseMode = vbFormControlMenu And Not cbClosable = True Then Cancel = True

End Sub

Private Sub UserForm_Terminate()
    Set ThisWorkbook.Maps.OperationSheet = Nothing
End Sub


'----------------------------------------------------------
' Methods
'----------------------------------------------------------

'----------------------------------------------------------
'-- Purpose       : Sets the progress bar's appearance at load : caption (custom or default)
'                   and, optionally, hides the messages list (compact mode).
'-- Prerequisites : none
'-- Invoked       : mxDataShapes>DrawDataShapes ; mxMaps>LoadMap ;
'                   mxMapSourceSheet>ControlNewMapSourceSheet, >TestMapDrawing ;
'                   mxMapsSvgImport>ImportSvgToMapSource ; mxSectorShapes>CreateAllSectorShapes
'-- Args          : bDisplayMessagesList - whether to show the messages list
'                   bWithCustomCaption   - whether the messages frame stays visible when hidden
'                   sFormCaption         - optional custom caption
'----------------------------------------------------------
Public Sub SetUfAppearanceOnLoading( _
    Optional ByVal bDisplayMessagesList As Boolean = True, _
    Optional ByVal bWithCustomCaption As Boolean = False, _
    Optional ByVal sFormCaption As String)
    
    On Error GoTo ErrH:
    
    cbClosable = False
    
    With Me
        .CLabel_PgrsBar_A_gneric_AAA.Width = 0
        If sFormCaption <> vbNullString Then
            fmodMessagesFunctions.SetFormTitle Me, sFormCaption
        Else
            fmodMessagesFunctions.SetFormTitle Me, ThisWorkbook.Maps.MapsLocalizer.GetText("UFM_UFPRGSBR_MSG_TITL_INPROGRESS")
        End If
        If bDisplayMessagesList = False Then
            .FrameC_Mssages_A_gneric_AAA.Visible = bWithCustomCaption
            .Height = 68
        End If
    End With
    
    Exit Sub
    
ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "ufProgressBar.SetUfAppearanceOnLoading", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Updates the progress bar to a fraction (0..1) : bar width, percentage
'                   label, and the "done" caption at 100%.
'-- Prerequisites : none
'-- Invoked       : mxDataShapes>DrawDataShapes ; mxMaps>LoadMap ;
'                   mxMapSourceSheet>ControlNewMapSourceSheet, >TestMapDrawing ;
'                   mxMapsSvgImport>ImportSvgToMapSource ; mxSectorShapes>CreateAllSectorShapes
'-- Args          : iProgression - the progress fraction (0 to 1)
'----------------------------------------------------------
Public Sub UpdateProgressBar(ByVal iProgression As Single)
    
    On Error GoTo ErrH:
    
    With Me
        .CLabel_Prgresn_A_gneric_AAA.Caption = Format(iProgression, "0%")
        If iProgression > 0.48 Then .CLabel_Prgresn_A_gneric_AAA.ForeColor = vbWhite
        .CLabel_PgrsBar_A_gneric_AAA.Width = iProgression * (.CLabel_BackLbl_A_gneric_AAA.Width)
        If iProgression >= 1 Then
            .Caption = ThisWorkbook.Maps.MapsLocalizer.GetText("UFM_UFPRGSBR_MSG_TITL_TASKDONE")
            cbClosable = True
        End If
        End With
    DoEvents
    
    Exit Sub
    
ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "ufProgressBar.UpdateProgressBar", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Appends a message line (tick label + text label) to the messages list,
'                   growing the scroll area, then applies the default formatting if asked.
'-- Prerequisites : none
'-- Invoked       : mxDataShapes>DrawDataShapes ; mxMapSourceSheet>ControlNewMapSourceSheet,
'                   >TestMapDrawing ; mxMapsSvgImport>ImportSvgToMapSource ;
'                   mxSectorShapes>CreateAllSectorShapes
'-- Args          : sMssg       - the message text
'                   bDfltFormat - whether to apply the default (ok) formatting
'----------------------------------------------------------
Public Sub AddMessage(ByVal sMssg As String, Optional ByVal bDfltFormat As Boolean = True)

    On Error GoTo ErrH:

Const sngMSGHEIGHT      As Single = 15
Const sngMARGINSIZE     As Single = 5
Const sngLBLTCKWIDTH    As Single = 8

'---- hard cap. Past the cap the list stops growing and only the tally is kept, so the
'     caller's loops still run and still report a truthful count
    If clMsgsCount >= clMSGS_MAX Then
        clMsgsSuppressed = clMsgsSuppressed + 1
        If clMsgsSuppressed = 1 Then
            sMssg = "... (truncated list : " & clMSGS_MAX & " displayed messages)"
        Else
            Exit Sub
        End If
    End If

    clMsgsCount = clMsgsCount + 1

    With Me.FrameC_Mssages_A_gneric_AAA

    Dim sngTop As Single, sngRowH As Single
        sngTop = clScrlBrHeight 'running top (rows can be multi-line)

        With .Controls.Add("Forms.Label.1", csLABELTICK & clMsgsCount, True)
            .top = sngTop
            .Left = sngMARGINSIZE
            .Width = sngLBLTCKWIDTH
            .Height = sngMSGHEIGHT
            .TextAlign = 2
        End With

        Set moLastMessageLabel = .Controls.Add("Forms.Label.1", csLABELTEXT & clMsgsCount, True)
        With moLastMessageLabel
            .Left = sngLBLTCKWIDTH + sngMARGINSIZE
            .top = sngTop
            .WordWrap = True
            .Width = .Parent.InsideWidth - .Left - sngMARGINSIZE - 14  'fill width (leave room for the scrollbar)
            .TextAlign = 1
            .Caption = sMssg
            .AutoSize = True 'height grows to fit -> no overlap, no truncation
        End With

        sngRowH = .Controls(csLABELTEXT & clMsgsCount).Height
        If sngRowH < sngMSGHEIGHT Then sngRowH = sngMSGHEIGHT
        clScrlBrHeight = clScrlBrHeight + sngRowH

        If clScrlBrHeight > .Height Then
            .ScrollBars = fmScrollBarsVertical
            .ScrollHeight = clScrlBrHeight
            .ScrollTop = clScrlBrHeight
        End If

    End With
    
    If bDfltFormat Then Call FormatMessage(clMsgsCount)
    
    Me.Repaint
  
    Exit Sub
    
ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "ufProgressBar.AddMessage", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Formats a message line : a Wingdings tick (ok) or cross (not ok), bold
'                   when not ok, and the given color.
'-- Prerequisites : the message line exists.
'-- Invoked       : Me>AddMessage ; mxMapSourceSheet>ControlNewMapSourceSheet
'-- Args          : lMsgNmbr - the message number (0 = the last one)
'                   bOk      - ok (tick) or not (cross)
'                   vColor   - the text / tick color
'----------------------------------------------------------
Public Sub FormatMessage( _
    Optional ByVal lMsgNmbr As Long, _
    Optional ByVal bOk As Boolean = True, _
    Optional ByVal vColor As Variant = vbBlack)

    On Error GoTo ErrH:

    If lMsgNmbr = 0 Then lMsgNmbr = clMsgsCount

    With Me.FrameC_Mssages_A_gneric_AAA

        With .Controls(csLABELTICK & lMsgNmbr)
            .Font.Name = "Wingdings 2"
            If Not bOk Then .Font.Bold = True
            .Caption = IIf(bOk, "R", "S")
            .ForeColor = vColor
        End With
        
        With .Controls(csLABELTEXT & lMsgNmbr)
            .ForeColor = vColor
        End With
    
    End With

    Exit Sub
    
ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "ufProgressBar.FormatMessage", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Rewrites the last message added, instead of appending a new line. For
'                   per-item progress : AddMessage creates two MSForms controls per call,
'                   which is neither affordable nor readable on thousands of items
'-- Prerequisites : AddMessage was called at least once
'-- Invoked       : mxDataShapes>DrawDataShapes ; mxMapsSvgImport>ImportSvgToMapSource ;
'                   mxSectorShapes>CreateAllSectorShapes
'-- Args          : sMssg - the text replacing the last message
'----------------------------------------------------------
Public Sub UpdateLastMessage(ByVal sMssg As String)

    If moLastMessageLabel Is Nothing Then Exit Sub

'---- A live line is not a step message : AutoSize and WordWrap would recompute the layout
'     on every update and collapse the label into a narrow column. Fixed single line instead
    With moLastMessageLabel
        .AutoSize = False
        .WordWrap = False
        .Height = 15
        .Width = .Parent.InsideWidth - .Left - 19
        .Caption = sMssg
    End With

End Sub
