Attribute VB_Name = "xdevUtils"
'******************************************************************************
' MapeXlsm project - (c) B. Chevrier
' SPDX-License-Identifier: LicenseRef-MapeXlsm-1.1
' Licensed under the MapeXlsm License 1.1
' https://mapexlsm.fr/licence
' Third-party notices : see the NOTICE file
'******************************************************************************

'------------------------------------------------------------------------------
'
' Module name   :   xdevUtils
'
'------------------------------------------------------------------------------

Option Explicit

Private Sub ResetMapsAndAppEvents()
Dim v As mxMap
    Debug.Print "ResetMapsAndAppEvents"
    If Not ThisWorkbook.Maps Is Nothing Then ThisWorkbook.Maps.Clear
    Set ThisWorkbook.Maps = Nothing
    Set ThisWorkbook.AppEvtMngr = New mxAppEventsManager
    Set ThisWorkbook.Maps = New mxMaps
    ThisWorkbook.InitMapsLanguage
    DisplayMapeXlsmTab
End Sub
Private Sub wk2()
    ExportSrc
    ExtractRibbonStub
    
End Sub
Private Sub wk3()
    ThisWorkbook.IsAddin = False
End Sub
Private Sub wk4()
    ThisWorkbook.IsAddin = True
End Sub
Private Sub wk5()
    DisplayMapeXlsmTab
End Sub

Private Sub wk1()

End Sub

Private Sub wk3456()

End Sub

Private Sub wk78()
    BuildSourcesFromArgSheet
End Sub

Private Sub wk56()
    'injecterrors
    SmokeBaseline
    SmokeDrawMapWithRepresentation "MapS0015", "Test", XlChartType.xlBubble, "Grps0003"
    SmokeBaseline
End Sub

Private Sub wk45()
    MakeXlsmSeed
End Sub

Private Sub wk59()
  SmokeBaseline
  SmokeCheck
End Sub

Private Sub injecterrors()
    pbInjectLoadMapCrash = False
    pbInjectScaleMapCrash = False
    ResetMapsAndAppEvents
End Sub

Public Sub ToggleBackupGuard()
    With ThisWorkbook.AppEvtMngr
        .BackupGuardSuspended = Not .BackupGuardSuspended
        Debug.Print "-- backup guard " & IIf(.BackupGuardSuspended, "SUSPENDED : the map sheets' reserved rows are open", "active")
    End With
End Sub

Public Sub ResetWatch()
    With ThisWorkbook.Maps
        If .ActiveMap Is Nothing Then Debug.Print "!! ResetWatch : no active map": Exit Sub
        With .ActiveMap.MapShapes.MapShapesEventsWatch
            .StopWatching
            .StartWatching ThisWorkbook.Maps.ActiveMap.MapSheet
        End With
        Debug.Print "-- watch reset on " & .ActiveMap.MapSheet.Name
    End With
End Sub

