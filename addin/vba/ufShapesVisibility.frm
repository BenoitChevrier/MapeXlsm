VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} ufShapesVisibility 
   Caption         =   "Choisir la visibilité des éléments"
   ClientHeight    =   4620
   ClientLeft      =   120
   ClientTop       =   460
   ClientWidth     =   6860
   OleObjectBlob   =   "ufShapesVisibility.frx":0000
   StartUpPosition =   1  'CenterOwner
End
Attribute VB_Name = "ufShapesVisibility"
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
' Class name    : ufShapesVisibility
' Purpose       : allows to choose which shape is visible on map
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
' Private UserForm_Layout             ()                                                : uf layout : starts the control-events watcher (bridge)
' Private UserForm_Activate           ()                                                : uf activation : fills the display / hide listboxes, wires controls
' Private UserForm_QueryClose         (Cancel As Integer, CloseMode As Integer)         : uf closing (no-op)
' Private UserForm_Terminate          ()                                                : uf termination : stops the watcher, cleans up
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
    UfI18nID = peI18N_CONTAINER_NAME_UFSHAPESVIS
End Property


'----------------------------------------------------------
' Events (UserForm)
'----------------------------------------------------------

Private Sub UserForm_Initialize()

    On Error GoTo ErrH:

'---- Initializes cpMxControls
    Set cpMxControls = New Collection

'---- Localizes form
    ThisWorkbook.Maps.MapsLocalizer.LocalizeForm Me
    
'---- Initializes Map>UForms.ActiveUForm
    If Not ThisWorkbook.Maps.ActiveMap Is Nothing Then
        Set ThisWorkbook.Maps.ActiveMap.UForms.ActiveUForm = Me
    Else
        MsgBox ThisWorkbook.Maps.MapsLocalizer.GetText("UFM_UFSHPVIS_MSG_TEXT_LOADINGERROR"), vbExclamation
    End If
   
    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, Me.Name & ".UserForm_Initialize", Err.Description, Erl

End Sub

Private Sub UserForm_Layout()

    On Error GoTo ErrH:

Dim sUfName As String

    sUfName = Me.Name
    With ThisWorkbook.Maps.ActiveMap.UForms(sUfName).CtrlEventsBridge
    If Not .IsRunning Then .RunControlEventsWatcher Me
    End With

    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, sUfName & ".UserForm_Layout", Err.Description, Erl

End Sub

Private Sub UserForm_Activate()

    On Error GoTo ErrH:

Dim oSheet          As Worksheet
Dim mxMpShp         As Variant 'mxMapShape
Dim sLvl          As String
Dim sTypeTokenID    As String
Dim sShpTxt         As String
Dim n               As Long, m As Long

    Set oSheet = ActiveSheet
    With ThisWorkbook.Maps.ActiveMap.MapIDsHandler
        sLvl = .GetLvlFromID(ThisWorkbook.Maps.ActiveMap.UForms(Me.Name).CallerControl.Name)
        sTypeTokenID = .GetDataShapeTypeTokenID(ThisWorkbook.Maps.ActiveMap.UForms(Me.Name).CallerControl.Name)
    End With
            
    For Each mxMpShp In ThisWorkbook.Maps.ActiveMap.MapShapes.ByLevelAndTypeTokenID(sLvl, sTypeTokenID)
    
        If ThisWorkbook.Maps.ActiveMap.MapIDsHandler.GetMapObjectType(sTypeTokenID) = peSectorObjType Then
            If Not mxMpShp.IsMain Then GoTo SkipNonMainSectors:
            sShpTxt = ThisWorkbook.Maps.ActiveMap.Sectors(mxMpShp.SectorParentedID).GetLabel
        Else
           sShpTxt = mxMpShp.MapShapeText.Text
        End If

        If oSheet.Shapes(mxMpShp.ShapeUID).Visible = True Then
            With Me.CLstBx_DsplShp_A_gneric_AAA
            .AddItem sShpTxt
            .List(n, peCTL_CLSTBX_COLINDX_ALLUFS_DFLTKEYCOL) = mxMpShp.ShapeUID
            End With
            n = n + 1
        Else
            With Me.CLstBx_HideShp_A_gneric_AAA
            .AddItem sShpTxt
            .List(m, peCTL_CLSTBX_COLINDX_ALLUFS_DFLTKEYCOL) = mxMpShp.ShapeUID
            End With
            m = m + 1
        End If
        
SkipNonMainSectors:
    Next

    With ThisWorkbook.Maps.ActiveMap.UForms(Me.Name)

'---- Initializes Map>UForms(Me).EventsEnabled
    .EventsEnabled = True

'---- Sets controls events (except OnEnter)
    .RegisterControlsAsMxControl Me.MxControls
        
'---- Instantiates Map>UForms(Me).UserFormMxControls
    Set .UserFormMxControls = Me.MxControls
    
    End With
      
    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, Me.Name & ".UserForm_Activate", Err.Description, Erl

End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)

    On Error Resume Next
    ThisWorkbook.Maps.ActiveMap.UForms(Me.Name).ReleaseControls
    On Error GoTo 0

End Sub

Private Sub UserForm_Terminate()

    On Error GoTo ErrH:

    With ThisWorkbook.Maps.ActiveMap.UForms
    .Item(Me.Name).CtrlEventsBridge.EndControlEventsWatcher
    .Remove Me.Name
    Set .ActiveUForm = Nothing
    End With

    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, Me.Name & ".UserForm_Terminate", Err.Description, Erl

End Sub


