VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} ufImportFormatting 
   Caption         =   "Double-cliquez sur une carte existante"
   ClientHeight    =   2860
   ClientLeft      =   90
   ClientTop       =   410
   ClientWidth     =   4300
   OleObjectBlob   =   "ufImportFormatting.frx":0000
   ShowModal       =   0   'False
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "ufImportFormatting"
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
' Class name    : ufImportFormatting
' Purpose       : UI for handling map formatting
'
'------------------------------------------------------------------------------


'--------------------------------------
' Properties
'--------------------------------------
' MxControls                            Collection                          Read Only   : collection of uf controls as mxControls
' UfI18nID                              peI18N_CONTAINER_NAMES              Read Only   : uf as peI18N_CONTAINER_NAME
'--------------------------------------

'--------------------------------------
' Events (UserForm)
'--------------------------------------
' Private UserForm_Initialize         ()                                                : uf initialization
' Private UserForm_Activate           ()                                                : uf activation
' Private UserForm_QueryClose         (Cancel As Integer, CloseMode As Integer)         : uf closing : releases the controls
' Private UserForm_Terminate          ()                                                : uf termination
'--------------------------------------

Option Explicit

'----- Class property variables
Private cpMxControls                    As Collection ' collection of uf controls as mxControls


'----------------------------------------------------------
' Properties
'----------------------------------------------------------

Public Property Get MxControls() As Collection
    Set MxControls = cpMxControls
End Property

Public Property Get UfI18nID() As peI18N_CONTAINER_NAMES
    UfI18nID = peI18N_CONTAINER_NAME_UFIMPORTFMT
End Property


'----------------------------------------------------------
' Events (UserForm)
'----------------------------------------------------------

Private Sub UserForm_Initialize()

    On Error GoTo ErrH:
    
    Set cpMxControls = New Collection
    
    With ThisWorkbook.Maps
'---- Initializes Map>UForms>ActiveUForm
    If Not .ActiveMap Is Nothing Then
        Set .ActiveMap.UForms.ActiveUForm = Me
    Else
        MsgBox ThisWorkbook.Maps.MapsLocalizer.GetText("UFM_UFIFORMT_MSG_TEXT_LOADINGERROR"), vbExclamation
    End If
    End With
    
    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, Me.Name & ".UserForm_Initialize", Err.Description, Erl

End Sub

Private Sub UserForm_Activate()

Dim oSheet As Worksheet
    
    With ThisWorkbook.Maps
  
'---- Localizes user form
    .MapsLocalizer.LocalizeForm Me
    
'---- Fills listbox
    For Each oSheet In .MapsSheets.SheetsOfType(peOBJ_MTYPES_SHTTYPE_MAP, ActiveWorkbook, ActiveSheet.CodeName)
        Me.CLstBx_MapsSht.AddItem oSheet.Name
    Next

    With .ActiveMap.UForms(Me.Name)

'---- Initializes Map>UForms(Me).EventsEnabled
    .EventsEnabled = True

'---- Sets controls events (except OnEnter)
    .RegisterControlsAsMxControl Me.MxControls
        
'---- Instantiates Map>UForms(Me).UserFormMxControls
    Set .UserFormMxControls = Me.MxControls
      
    End With '.ActiveMap.UForms(Me.Name)
    
    End With 'ThisWorkbook.Maps

End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)

    On Error Resume Next
    ThisWorkbook.Maps.ActiveMap.UForms(Me.Name).ReleaseControls
    On Error GoTo 0

End Sub

Private Sub UserForm_Terminate()

    On Error GoTo ErrH:

    With ThisWorkbook.Maps.ActiveMap.UForms
    .Remove Me.Name
    Set .ActiveUForm = Nothing
    End With

    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, Me.Name & ".UserForm_Terminate", Err.Description, Erl

End Sub



