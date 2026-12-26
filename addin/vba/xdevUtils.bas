Attribute VB_Name = "xdevUtils"
'--------------------------
'
' Test module
'
'--------------------------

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

Public Sub ToggleBackupGuard()
    With ThisWorkbook.AppEvtMngr
        .BackupGuardSuspended = Not .BackupGuardSuspended
        Debug.Print "-- backup guard " & IIf(.BackupGuardSuspended, "SUSPENDED : the map sheets' reserved rows are open", "active")
    End With
End Sub

Private Sub wk3456()

MsgBox ThisWorkbook.Maps.MapsLocalizer.GetText("UFM_UFFORMTG_CTL_TTIP_CMBBOX_GRPCALC")

End Sub

'============================================

Private Sub wk78()
    'xdevMapshaper.SetTargetLibraryToProduct
    BuildSourcesFromArgSheet
End Sub

'============================================

Private Sub wk56()
    'injecterrors
    SmokeBaseline
    SmokeDrawMapWithRepresentation "MapS0015", "Test", XlChartType.xlBubble, "Grps0003"
    SmokeBaseline
End Sub

Private Sub wk1()

Dim l, c, v, k, m, g, t, r, sh, d, ch, s, p, dd, uf, n, i, co, pt, sc, b, bo, ws
Dim la As Double, lo As Double, x, y As Double

For Each v In Array("2070", "3082", "1040", "1043", "1030", "1053", "1044", "1029", "1045", "1048", "1050", "1032", "1026", "1038"): xdevAuditUiOverflow CStr(v): Next

End Sub

Public Sub ProbeGeocodedIDs()
Dim mxGC As mxGeoCodedShape
    With ThisWorkbook.Maps.ActiveMap
        For Each mxGC In .GeocodedShapes
            Debug.Print mxGC.ShapeUID, Len(mxGC.ShapeUID), .MapIDsHandler.HasIDAMapObjectPrefix(mxGC.ShapeUID)
        Next
    End With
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

Private Sub wk101()
    On Error GoTo ErrH:
    ThisWorkbook.Maps.ActiveMap.MapFormatter.Order
    Exit Sub
ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "wk101", Err.Description, Erl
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

