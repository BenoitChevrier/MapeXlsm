VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} ufLicence 
   Caption         =   "Licence MapeXlsm"
   ClientHeight    =   6280
   ClientLeft      =   110
   ClientTop       =   450
   ClientWidth     =   8660.001
   OleObjectBlob   =   "ufLicence.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "ufLicence"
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
' Class name    : ufLicence
' Purpose       : the licence manager : shows the current regime, takes a pasted code and hands
'                 it to mxMapsLicence, and offers the two settings a licence unlocks.
' Depends on    : mxMapsLicence (the only thing that reads or writes a licence), mxMapsLocalizer
'
'------------------------------------------------------------------------------


'--------------------------------------
' Properties
'--------------------------------------
' UfI18nID                              peI18N_CONTAINER_NAMES              Read Only   : uf as peI18N_CONTAINER_NAME
'--------------------------------------

'--------------------------------------
' Events (UserForm)
'--------------------------------------
' Private UserForm_Activate             ()                                              : localizes, then shows the current regime
'--------------------------------------

'--------------------------------------
' Events (Controls)
'--------------------------------------
' Private CmdBtn_LicActv_Click          ()                                              : hands the pasted code to mxMapsLicence
' Private CmdBtn_LicClos_Click          ()                                              : closes
' Private ChkBox_LicMntn_Change         ()                                              : the product mention, licensee only
' Private ChkBox_LicProt_Change         ()                                              : map-sheet protection at save, licensee only
'--------------------------------------

'--------------------------------------
' Methods
'--------------------------------------
' Private RefreshState                  ()                                              : re-reads the regime and re-paints every control from it
' Private GetText                       (ByVal sStringID As String) As String           : localized string, interface language
'--------------------------------------

Option Explicit

'-- guards the two checkboxes : RefreshState sets their Value, which fires Change, which would
'   write the setting back. Same pattern as the combos of ufMapChoice
Private cbSettingFromCode               As Boolean


'----------------------------------------------------------
' Properties
'----------------------------------------------------------

Public Property Get UfI18nID() As peI18N_CONTAINER_NAMES
    UfI18nID = peI18N_CONTAINER_NAME_UFLICENCE
End Property


'----------------------------------------------------------
' Events (UserForm)
'----------------------------------------------------------

Private Sub UserForm_Activate()

    On Error GoTo ErrH:

    ThisWorkbook.Maps.MapsLocalizer.LocalizeForm Me
    RefreshState

    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, Me.Name & ".UserForm_Activate", Err.Description, Erl

End Sub


'----------------------------------------------------------
' Events (Controls)
'----------------------------------------------------------

'----------------------------------------------------------
'-- Purpose       : Hands the pasted code to mxMapsLicence, then reports
'-- N.B           : the form decides Nothing about the licence : it passes the text and reads
'                   back IsValid and LastError. Every rule about what a licence is lives in
'                   mxMapsLicence, and one seam is the whole point of that class
'----------------------------------------------------------
Private Sub CmdBtn_LicActv_Click()

    On Error GoTo ErrH:

Dim bInstalled As Boolean

    If Len(Trim$(Me.TxtBox_LicCode.Text)) = 0 Then
        MsgBox GetText("UFM_UFLICENC_MSG_TEXT_NOCODEPASTED"), vbExclamation
        Me.TxtBox_LicCode.SetFocus
        Exit Sub
    End If

    bInstalled = ThisWorkbook.Maps.MapsLicence.InstallLicence(Me.TxtBox_LicCode.Text)

    If bInstalled Then
        Me.TxtBox_LicCode.Text = vbNullString
        MsgBox GetText("UFM_UFLICENC_MSG_TEXT_LICENCEINSTALLED") & vbCrLf & vbCrLf & _
               ThisWorkbook.Maps.MapsLicence.Describe, vbInformation
    Else
        MsgBox GetText("UFM_UFLICENC_MSG_TEXT_LICENCEREFUSED") & vbCrLf & vbCrLf & _
               ThisWorkbook.Maps.MapsLicence.LastError, vbExclamation
    End If

    RefreshState

    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, Me.Name & ".CmdBtn_LicActv_Click", Err.Description, Erl

End Sub

Private Sub CmdBtn_LicClos_Click()

    On Error GoTo ErrH:

    Unload Me

    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, Me.Name & ".CmdBtn_LicClos_Click", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : The product mention, which only a licensee may turn off
'-- N.B           : the Let of mxMapsLicence raises while the mention is due, on purpose. The box
'                   is disabled in that case, so reaching here would be a programming fault - and
'                   it would be reported as one rather than silently ignored
'----------------------------------------------------------
Private Sub ChkBox_LicMntn_Change()

    On Error GoTo ErrH:

    If cbSettingFromCode Then Exit Sub
    ThisWorkbook.Maps.MapsLicence.ShowsProductMention = Me.ChkBox_LicMntn.Value

    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, Me.Name & ".ChkBox_LicMntn_Change", Err.Description, Erl

End Sub

Private Sub ChkBox_LicProt_Change()

    On Error GoTo ErrH:

    If cbSettingFromCode Then Exit Sub
    ThisWorkbook.Maps.MapsLicence.MapsMustBeProtected = Me.ChkBox_LicProt.Value

    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, Me.Name & ".ChkBox_LicProt_Change", Err.Description, Erl

End Sub


'----------------------------------------------------------
' Methods
'----------------------------------------------------------

'----------------------------------------------------------
'-- Purpose       : Re-reads the regime and re-paints every control from it
'-- Prerequisites : none
'-- Invoked       : Me>UserForm_Activate, >CmdBtn_LicActv_Click
'-- N.B           : One source of truth, read here and nowhere else in the form. The two
'                   checkboxes are set under cbSettingFromCode, their Change event otherwise
'                   writing back the value that was just read
'----------------------------------------------------------
Private Sub RefreshState()

    On Error GoTo ErrH:

Dim bLicensed As Boolean
Dim bCovered  As Boolean

    With ThisWorkbook.Maps.MapsLicence

        bLicensed = .IsValid
        bCovered = .CoversThisRelease
        Me.CLabel_LicStat.Caption = .Describe

        '-- the code box is greyed under a licence covering this release ; it stays open under one that does
        '   not cover it, for the renewal code
        Me.LabelC_LicCode.Enabled = Not bCovered
        Me.TxtBox_LicCode.Enabled = Not bCovered
        Me.CmdBtn_LicActv.Enabled = Not bCovered
        Me.LabelC_LicShop.Visible = Not bCovered

        '-- under a licence that does not cover this release, the mention is due again and its box greys ;
        '   protection stays the licensee's choice
        Me.FrameC_LicSets.Enabled = bLicensed
        Me.ChkBox_LicMntn.Enabled = Not .ProductMentionIsMandatory
        Me.ChkBox_LicProt.Enabled = bLicensed
        
        cbSettingFromCode = True
        Me.ChkBox_LicMntn.Value = .ShowsProductMention
        Me.ChkBox_LicProt.Value = .MapsMustBeProtected
        cbSettingFromCode = False

    End With

    Exit Sub

ErrH:
    '-- capture first : the flag reset below must not be what Err reports
    Dim lErrN As Long, sErrSrc As String, sErrDesc As String, lErrLine As Long
    lErrN = Err.Number: sErrSrc = Err.Source: sErrDesc = Err.Description: lErrLine = Erl
    cbSettingFromCode = False
    fmodErrors_DisplayError lErrN, sErrSrc, Me.Name & ".RefreshState", sErrDesc, lErrLine

End Sub

'----------------------------------------------------------
'-- Purpose       : Localized string, interface language
'-- Invoked       : Me, throughout
'----------------------------------------------------------
Private Function GetText(ByVal sStringID As String) As String
    GetText = ThisWorkbook.Maps.MapsLocalizer.GetText(sStringID)
End Function


