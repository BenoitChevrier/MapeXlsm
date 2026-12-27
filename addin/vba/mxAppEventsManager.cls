VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "mxAppEventsManager"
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
' Class name    :   mxAppEventsManager
' Hierarchy     :   ThisWorkbook > mxAppEventsManager
' Purpose       :   Application-events sink (WithEvents) : routes workbook / sheet
'                   activation, close, print, new-sheet and delete to the map model.
' Depends on    :   mxMaps, mxMap, mxMapsSheets, mmodCustomRibbon, gpcEventsSuspension
'
'------------------------------------------------------------------------------


'--------------------------------------
' Properties
'--------------------------------------
' SheetBeingAdded                       Boolean                                 Read-Only   : a new sheet is being added (selection-pane guard)
' BackupGuardSuspended                  Boolean                                 Read-Write  : the backup guard stands down (dev : xdevUtils>ToggleBackupGuard) ; False at each new instance
'--------------------------------------

'--------------------------------------
' Events (Class)
'--------------------------------------
' Private coAppEvent_WorkbookActivate         (ByVal wb As Workbook)                        : (re)loads maps + sets ActiveMap on activation
' Private coAppEvent_WorkbookDeactivate       (ByVal wb As Workbook)                        : remembers and closes the pane when the user leaves a workbook
' Private coAppEvent_WorkbookBeforePrint      (ByVal wb As Workbook, Cancel As Boolean)     : enforces a supported paper size + syncs orientation
' Private coAppEvent_WorkbookBeforeClose      (ByVal wb As Workbook, Cancel As Boolean)     : removes the closed workbook's maps ; handles the save prompt
' Private coAppEvent_WorkbookBeforeSave       (ByVal wb As Workbook, _
'                                              ByVal SaveAsUI As Boolean, Cancel As Boolean): protects the maps before the file is written ; takes a Save As over
' Private coAppEvent_WorkbookAfterSave        (ByVal wb As Workbook, _
'                                                                ByVal Success As Boolean)  : frees the maps the save protected
' Private coAppEvent_SheetActivate            (ByVal sh As Object)                          : the guard (mxMaps>GuardSheetSwitch), then ActiveMap + ribbon visibility
' Private coAppEvent_SheetDeactivate          (ByVal sh As Object)                          : notes the sheet left, saves attributes, handles selection pane
' Private coAppEvent_SheetChange              (ByVal sh As Object, ByVal Target As Range)   : undoes a user change that touched or moved a map's backup rows
' Private coAppEvent_SheetBeforeDelete        (ByVal sh As Object)                          : reminder : deletion handled in mmodCustomMenus
'--------------------------------------

'--------------------------------------
' Methods
'--------------------------------------
' Private BeginSaveProtection                 (ByVal wb As Workbook)                        : saved state : attributes written, watcher suspended, free maps protected
' Private EndSaveProtection                   (ByVal wb As Workbook, ByVal bSaved Boolean)  : working state : protected maps freed, watcher resumed, Saved restored
' Private WorkbookHasMaps                     (ByVal wb As Workbook) As Boolean             : the workbook holds at least one map sheet
' Private IsEchoOfLastUndo                    (ByVal sh As Object, _
'                                              ByVal Target As Range) As Boolean            : the change is the echo of the backup guard's own last undo
' Private RememberLastUndo                    (ByVal sh As Object, ByVal Target As Range)   : snapshots the change the guard has just undone
' Private ForgetLastUndo                      ()                                            : drops that snapshot
' Private AreSameValues                       (ByVal vA As Variant, _
'                                              ByVal vB As Variant) As Boolean              : two Value2 reads hold the same values, cell for cell
' Private IsSameCellValue                     (ByVal vA As Variant, _
'                                              ByVal vB As Variant) As Boolean              : two cell values are the same, type included
'--------------------------------------

Option Explicit

'----- Class instance variable
Private WithEvents coAppEvent           As Application
Attribute coAppEvent.VB_VarHelpID = -1

'----- Class properties variables
Private cpSheetBeingAdded               As Boolean
Private cpBackupGuardSuspended          As Boolean

'----- Class variables
Private ccSheetsProtectedForSave        As Collection   'the map sheets protected for the save in progress, freed after it
Private coWatchSuspendedMap             As mxMap        'the active map whose watcher the save suspended
Private cbSavingByCode                  As Boolean      'the Save As this sink runs itself : its own save events do nothing
Private coLastUndoSheet                 As Object       'the last change the backup guard undid : its sheet,
Private csLastUndoAddress               As String       '   its address,
Private cvLastUndoValues                As Variant      '   and the values the undo left there (Me>IsEchoOfLastUndo)

'----- Class constants
Private Const clECHO_MAXCELLS           As Long = 10000 'above, no snapshot : whole rows or columns raise no echo


'----------------------------------------------------------
' Properties
'----------------------------------------------------------

Public Property Get SheetBeingAdded() As Boolean
    SheetBeingAdded = cpSheetBeingAdded
End Property

Public Property Let BackupGuardSuspended(ByVal bSuspended As Boolean)
    cpBackupGuardSuspended = bSuspended
End Property

Public Property Get BackupGuardSuspended() As Boolean
    BackupGuardSuspended = cpBackupGuardSuspended
End Property


'----------------------------------------------------------
' Class Events : workbook
'----------------------------------------------------------

'------------------------------------------------
'-- Purpose       : Populates ThisWorkBook.Maps when a workbook containing maps is opened and initializes ThisWorkBook.Maps.ActiveMap if activesheet is a map
'                   Runs the guard first (mxMaps>GuardSheetSwitch), and leaves the map of the workbook left
'-- Invoked       : At any workbook opening
'-- Args          : Opened workbook
'------------------------------------------------
Private Sub coAppEvent_WorkbookActivate(ByVal wb As Workbook)

    On Error GoTo ErrH:
    
    With ThisWorkbook.Maps
            
'---- The guard (mxMaps>GuardSheetSwitch) : a switch by code goes on ; a running operation, or windows
'     open on the sheet left, let the user go on or send them back. Excel defers a workbook activation
'     made by the user until the running macro ends : during a drawing, the operation branch is not
'     reached in time
        If .GuardSheetSwitch(True) Then Exit Sub

'---- A shipped library the user has just shown : warned once that nothing typed into it will be saved. The
'     add-in shows one for a moment to copy a sheet out of it : nothing to say then
        If Not .IsSheetSwitchByCodeHoldActive Then .MapsLibraries.WarnShippedLibraryShown wb

'---- Unprotect protected maps : the map sheets go back to the working state before anything reads
        .SetWorkbookMapsProtection wb, False

'---- The active map of the workbook left is left properly : attributes saved, watch stopped. A workbook
'     switch runs no SheetDeactivate
        If Not .ActiveMap Is Nothing Then
            If Not .ActiveMap.MapSheet.Parent Is wb Then .LeaveActiveMap
        End If

'---- A sheet the user has just copied into this workbook gets its codename, so its type
        If Not .IsSheetSwitchByCodeHoldActive And Not .MapDrawingInProgress Then _
            .MapsSheets.NameCopiedSheet wb.ActiveSheet, .SheetSwitchOrigin

'---- Initializes ThisWorkBook.Maps.ActiveMap if the active sheet is a map and handles custom ribbon visibility
    Select Case True
        Case .MapsSheets.IsAMapSheet(ActiveSheet.CodeName)
            'Twin of coAppEvent_SheetActivate : never (re)load a map while the drawing wizard owns it (Alt-Tab back mid-wizard would destroy the embryo ActiveMap)
            If .MapDrawingInProgress = False Then .SetActiveMap
            mmodCustomRibbon.DisplayMapeXlsmTab
        Case .MapsSheets.IsAProcessedMapSourceSheet(ActiveSheet), .MapsSheets.IsAMapSourceSheet(ActiveSheet.CodeName)
            If Not .ActiveMap Is Nothing Then .LeaveActiveMap
            mmodCustomRibbon.DisplayMapeXlsmTab
        Case Else
        '-- e.g. a template copied from the add-in (CopySheetTo) : the copy is active, the map is left
            If Not .ActiveMap Is Nothing Then .LeaveActiveMap
            mmodCustomRibbon.DisplayMapeXlsmTab
    End Select
    
    End With

    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mxAppEventsManager.coAppEvent_WorkbookActivate", Err.Description, Erl

End Sub

'------------------------------------------------
'-- Purpose       : Remembers and closes the pane when the user leaves a workbook ; notes the sheet left,
'                   where the guard sends the user back if he stays (mxMaps>SheetSwitchOrigin)
'-- Prerequisites : ThisWorkbook.Maps is alive
'-- Invoked       : Every time a workbook is deactivated
'-- Args          : wb - the workbook being left
'-- N.B           : the twin of coAppEvent_SheetDeactivate at workbook level. The pane belongs
'                   to the application : without this it stayed open over the workbook switched
'                   to, and the map left behind lost the state it was in
'------------------------------------------------
Private Sub coAppEvent_WorkbookDeactivate(ByVal wb As Workbook)

    On Error GoTo ErrH:
    
    If wb Is ThisWorkbook Then Exit Sub
    If ThisWorkbook.Maps Is Nothing Then Exit Sub

'---- The sheet the user leaves : where the guard sends him back if he stays (mxMaps>GuardSheetSwitch)
    Set ThisWorkbook.Maps.SheetSwitchOrigin = wb.ActiveSheet

ThisWorkbook.Maps.RememberAndHideSelectionPane wb.ActiveSheet

    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mxAppEventsManager.coAppEvent_WorkbookDeactivate", Err.Description, Erl

End Sub

'------------------------------------------------
'-- Purpose       : Before printing a map sheet, enforces a supported paper size
'                   (A4 / A3 ; reverts + warns otherwise) and syncs the orientation into
'                   MapLayout, then invalidates the ribbon.
'-- Prerequisites : ThisWorkbook.Maps.ActiveMap ; the active sheet is a map.
'-- Invoked       : Excel Application.WorkbookBeforePrint event
'-- Args          : wb     - the workbook being printed
'                   Cancel - [in/out] set True to cancel the print
'------------------------------------------------
Private Sub coAppEvent_WorkbookBeforePrint(ByVal wb As Workbook, Cancel As Boolean)

    On Error GoTo ErrH:

Dim lBefore As Long

    If ThisWorkbook.Maps.ActiveMap Is Nothing Then Exit Sub
    If Not ThisWorkbook.Maps.MapsSheets.IsAMapSheet(ActiveSheet.CodeName) Then Exit Sub

    lBefore = ActiveSheet.PageSetup.PaperSize
    ThisWorkbook.Maps.ActiveMap.MapShapes.MapShapesEventsWatch.CheckPageSetupChange
    '-- unsupported paper reverted by the consumer -> abort the print
    If ActiveSheet.PageSetup.PaperSize <> lBefore Then Cancel = True

    Exit Sub

ErrH:
    
    fmodErrors_DisplayError Err.Number, Err.Source, "mxAppEventsManager.coAppEvent_WorkbookBeforePrint", Err.Description, Erl
End Sub

'------------------------------------------------
'-- Purpose       : Removes all closed workbook maps from ThisWorkBook>Maps. Bypasses Excel standard saving message
'-- Invoked       : At any workbook closing
'-- Args          : Closed workbook
'------------------------------------------------
Private Sub coAppEvent_WorkbookBeforeClose(ByVal wb As Workbook, Cancel As Boolean)

    On Error GoTo ErrH:

Dim bSavedBeforeClosing As Boolean
Dim vMsgResult  As VbMsgBoxResult
Dim vResult As Variant

'---- The add-in itself is closing (end of Excel session) : nothing to prompt nor purge - its
'     own Workbook_BeforeClose runs the teardown (Maps>ShutDown : libraries, then model).
    If wb Is ThisWorkbook Then Exit Sub

    If Not ThisWorkbook.Maps Is Nothing Then
        With ThisWorkbook.Maps

        '-- a shipped library closes without saving (read-only by design, User build) : nothing else
        '   in this handler concerns it
        If .MapsLibraries.GuardShippedLibraryOnClose(wb) Then
            mmodCustomRibbon.DisplayMapeXlsmTab
            Exit Sub
        End If

        bSavedBeforeClosing = wb.Saved
        
        .MapsTranslationAuthoring.GuardTranslationMatrixOnClose wb, Cancel
        If Cancel Then Exit Sub
        
        .RememberAndHideSelectionPane wb.ActiveSheet

        If WorkbookHasMaps(wb) Then
            If Not bSavedBeforeClosing Then
                vMsgResult = MsgBox(.MapsLocalizer.GetText("RBN_CSTRIBBN_MSG_TEXT_SAVEBEFOREEXITING"), vbYesNoCancel + vbExclamation)
                Select Case vMsgResult
                    Case vbYes
                        If Not .ActiveMap Is Nothing Then _
                            .ActiveMap.MapShapes.SaveMapShapesAttributesTable
                        .SetWorkbookMapsProtection wb, True
                        wb.Save
                        .RemoveAllWorkBookMaps wb
                        Set .ActiveMap = Nothing
                    Case vbNo
                        .RemoveAllWorkBookMaps wb
                        Set .ActiveMap = Nothing
                        wb.Saved = True 'Workbook is not saved but saved flag is set to true in order to avoid Excel standard message
                    Case vbCancel
                        Cancel = True
                        Exit Sub
                End Select
            Else
                If Not .ActiveMap Is Nothing Then _
                    .ActiveMap.MapShapes.SaveMapShapesAttributesTable
                .SetWorkbookMapsProtection wb, True
                wb.Save
                .RemoveAllWorkBookMaps wb
                Set .ActiveMap = Nothing
            End If
        End If

        End With
    
    End If

    'Reactivates map ribbon (wb is never the add-in here : early-exit above)
    mmodCustomRibbon.DisplayMapeXlsmTab

    Exit Sub
    
ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mxAppEventsManager.coAppEvent_WorkbookBeforeClose", Err.Description, Erl

End Sub

'------------------------------------------------
'-- Purpose       : Protects the free map sheets, with their credits notice, before Excel writes the
'                   file ; WorkbookAfterSave frees them
'-- Invoked       : At any workbook save (Ctrl+S, Save, Save As, wb.Save by code)
'-- Args          : wb       - the workbook saved
'                   SaveAsUI - Excel is about to show the Save As dialog
'                   Cancel   - [out] cancels Excel's own save
'-- N.B           : a save as is taken over : its dialog may be cancelled, Excel then raises no AfterSave,
'                   and the maps would stay protected. So Excel's save is cancelled and this sink shows
'                   the dialog itself (xlDialogSaveAs), freeing the maps whatever the answer. The save
'                   events which that dialog raises are ignored (cbSavingByCode)
'-- N.B           : xlDialogSaveAs works on the active workbook : a Save As of another one (by code)
'                   keeps Excel's own path - protected before, freed by AfterSave
'------------------------------------------------
Private Sub coAppEvent_WorkbookBeforeSave(ByVal wb As Workbook, ByVal SaveAsUI As Boolean, Cancel As Boolean)

    On Error GoTo ErrH:

Dim bSaved As Boolean

    If cbSavingByCode Then Exit Sub                 'the save this sink runs itself
    If wb Is ThisWorkbook Then Exit Sub
    If ThisWorkbook.Maps Is Nothing Then Exit Sub
    '-- a map the user copied and never activated since : the file never holds one without a codename
    ThisWorkbook.Maps.MapsSheets.NameCopiedMaps wb
    If Not WorkbookHasMaps(wb) Then Exit Sub

    If SaveAsUI And (wb Is ActiveWorkbook) Then
        Cancel = True
        BeginSaveProtection wb
        cbSavingByCode = True
        bSaved = Application.Dialogs(xlDialogSaveAs).Show
        cbSavingByCode = False
        EndSaveProtection wb, bSaved
    Else
        BeginSaveProtection wb
    End If

    Exit Sub

ErrH:
    Dim lErrN As Long, sErrSrc As String, sErrDesc As String, lErrLine As Long
    lErrN = Err.Number: sErrSrc = Err.Source: sErrDesc = Err.Description: lErrLine = Erl
    '-- never leave the maps locked in the session, nor the flag raised
    cbSavingByCode = False
    On Error Resume Next
    EndSaveProtection wb, False
    On Error GoTo 0
    fmodErrors_DisplayError lErrN, sErrSrc, "mxAppEventsManager.coAppEvent_WorkbookBeforeSave", sErrDesc, lErrLine

End Sub

'------------------------------------------------
'-- Purpose       : Frees the map sheets WorkbookBeforeSave protected, once the file is written
'-- Invoked       : After any workbook save
'-- Args          : wb      - the workbook saved
'                   Success - the save went through
'-- N.B           : nothing to do when BeforeSave began nothing (another workbook, no map, the Save As
'                   this sink ran itself - already freed by BeforeSave)
'------------------------------------------------
Private Sub coAppEvent_WorkbookAfterSave(ByVal wb As Workbook, ByVal Success As Boolean)

    On Error GoTo ErrH:

    If cbSavingByCode Then Exit Sub
    If ccSheetsProtectedForSave Is Nothing And coWatchSuspendedMap Is Nothing Then Exit Sub

    EndSaveProtection wb, Success

    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mxAppEventsManager.coAppEvent_WorkbookAfterSave", Err.Description, Erl

End Sub

'------------------------------------------------
'-- Purpose       : Opens ufAddNewSheet if necessary and adds a new worksheet with the proper codename
'-- Prerequisites : ThisWorkBook.Maps.PreviousSheetName, ThisWorkBook.Maps.MapSheetToAddType
'-- Invoked       : Every time a new sheet is added programmatically or by user's choice
'-- Args          : Active workbook
'------------------------------------------------
Private Sub coAppEvent_WorkbookNewSheet(ByVal wb As Workbook, ByVal sh As Object)
    
    On Error GoTo ErrH:
    
    
    With ThisWorkbook.Maps

'---- Exits sub when a new sheet is added to this add-in
'   i.e. when a new map source sheet or a new groups lists sheet is added
    If wb.Name = ThisWorkbook.Name Then Exit Sub
    
'---- Sets class flag 'SheetBeingAdded' to true.
'   Allows correct selection pane handling when a new sheet is added from a map where selection pane is opened
    cpSheetBeingAdded = True
    
'---- Remembers and hides the selection pane
    If .MapsSheets.SheetExistsByName(ActiveWorkbook, .PreviousSheetName) Then
        .RememberAndHideSelectionPane .MapsSheets.SetSheet(ActiveWorkbook, .PreviousSheetName)
    Else
        .RememberAndHideSelectionPane Nothing
    End If
    
'---- Hides custom ribbon
    mmodCustomRibbon.DisplayMapeXlsmTab '.HideMapeXlsmTab
    
'---- Swaps the inserted blank sheet for a copy of the type's template
    Select Case .MapSheetToAddType

        Case peOBJ_MTYPES_SHTTYPE_STANDARDXL
            'Nothing

        Case peOBJ_MTYPES_SHTTYPE_MAP 'Map sheet
        '-- the blank sheet has just been inserted : the flow is the same as the ribbon's,
        '   so it lives in one place. Unreachable as long as no caller arms MapSheetToAddType
        '   before an unguarded Add - kept so that route stays correct if one ever does
            .AddNewMapSheet
            
        Case peOBJ_MTYPES_SHTTYPE_DATA

        Case peOBJ_MTYPES_SHTTYPE_MAPSOURCE
        
        Case peOBJ_MTYPES_SHTTYPE_GROUPS
            'the real groups list would be created by user using ribbon : nothing to do

        Case Else
            '-- unreachable by design : uno caller arms another type. A new one
            MsgBox "MapeXlsm : unhandled sheet type " & .MapSheetToAddType, vbExclamation

    End Select

'---- Reinitializes ThisWorkBook.Maps.MapSheetToAddType
    .MapSheetToAddType = peOBJ_MTYPES_SHTTYPE_STANDARDXL

    End With

    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mxAppEventsManager.coAppEvent_WorkbookNewSheet", Err.Description, Erl
    ThisWorkbook.Maps.MapDrawingInProgress = False
    Set ThisWorkbook.Maps.ActiveMap = Nothing
    ThisWorkbook.Maps.RemoveMap ThisWorkbook.Maps.MapForSheet(ActiveSheet)
    Application.ScreenUpdating = True

End Sub


'----------------------------------------------------------
' Class Events : sheet
'----------------------------------------------------------

'------------------------------------------------
'-- Purpose       : Runs the guard first (mxMaps>GuardSheetSwitch), then sets the active map and shows or
'                   hides custom ribbon tab
'-- Prerequisites : ThisWorkBook.Maps ; mmodCustomRibbon
'-- Invoked       : Every time a sheet is activated
'-- Args          : Activated sheet
'------------------------------------------------
Private Sub coAppEvent_SheetActivate(ByVal sh As Object)

    On Error GoTo ErrH:
    
    With ThisWorkbook.Maps
    
    '-- Destroys the userform wrappers parked by earlier unloads, on a clean stack, and before the
    '   guard : the guard may itself unload windows, and draining in that same stack is what this
    '   line exists to avoid. The wrappers it parks are drained at the next clean point (the next
    '   SheetActivate on that map, mxUForms>AddUForm, >Clear). .ActiveMap is still the map being
    '   left - the one that parked them
    If Not .ActiveMap Is Nothing Then .ActiveMap.UForms.DrainUFormsToRelease

    '-- The guard (mxMaps>GuardSheetSwitch) : a switch by code goes on ; a running operation, or
    '   windows open on the sheet left, let the user go on or send him back
    If .GuardSheetSwitch Then Exit Sub

    '-- A sheet the user has just duplicated gets its codename, so its type : everything below reads it
    If Not .IsSheetSwitchByCodeHoldActive And Not .MapDrawingInProgress Then _
        .MapsSheets.NameCopiedSheet sh, .SheetSwitchOrigin

    '-- Clears MapShapesAttributes snapshot before leaving the map
    '   .ActiveMap here is still the map being lef, before .SetActiveMap below).
    If Not .ActiveMap Is Nothing Then .ActiveMap.MapShapes.ClearFormattingSnapshot

    Select Case True
    
        Case .MapsSheets.IsAMapSheet(ActiveSheet.CodeName)
            'Public variables handling
            If .MapDrawingInProgress = False Then .SetActiveMap
            ' Ribbon handling
            mmodCustomRibbon.DisplayMapeXlsmTab
            If Not .ActiveMap Is Nothing Then _
              .ActiveMap.MapShapes.MapShapesEventsWatch.CheckPageSetupChange
        
        Case .MapsSheets.IsAProcessedMapSourceSheet(ActiveSheet), .MapsSheets.IsAMapSourceSheet(ActiveSheet.CodeName)
            ' Ribbon handling
            If Not .ActiveMap Is Nothing Then Set .ActiveMap = Nothing
            mmodCustomRibbon.DisplayMapeXlsmTab
        
        Case Else
            If Not .ActiveMap Is Nothing Then Set .ActiveMap = Nothing
            mmodCustomRibbon.DisplayMapeXlsmTab
    
    End Select
    
    End With

    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mxAppEventsManager.coAppEvent_SheetActivate", Err.Description, Erl

End Sub

'------------------------------------------------
'-- Purpose       : Notes the sheet left (mxMaps>SheetSwitchOrigin), handles selection pane visibility,
'                   and leaves the active map (attributes saved, watch stopped). The windows are no more
'                   its business : the guard decides at activation (coAppEvent_SheetActivate)
'-- Prerequisites : ThisWorkBook.Maps.MapDrawingInProgress ; ThisWorkBook.Maps.MapDrawingCanceled
'-- Invoked       : Every time a sheet is deactivated
'-- Args          : Deactivated sheet
'------------------------------------------------
Private Sub coAppEvent_SheetDeactivate(ByVal sh As Object)

    On Error GoTo ErrH:
    
    With ThisWorkbook.Maps

'---- The sheet the user leaves : where the guard sends him back if he stays (mxMaps>GuardSheetSwitch)
    Set .SheetSwitchOrigin = sh

    ' In case a new map is added from wsh sheet but immediatly deleted by closing ufMapChoice,
    ' coAppEvent_SheetDeactivate is triggered after adding/deleting the new worksheet with wsh sheet as argument,
    ' although wsh sheet has been activated after new map sheet deleting
'                                        The following lines skip that deactivation of the wsh sheet
    If .MapDrawingCanceled Then
        ' Resets MapDrawingCanceled flag
        If Not cpSheetBeingAdded Then
            .MapDrawingCanceled = False
            Exit Sub
        End If
    End If

'---- Handles selection pane visibility and SheetBeingAdded property
    If TypeName(sh) = "Worksheet" Then
    If cpSheetBeingAdded = False Then
            .PreviousSheetName = sh.Name
            'Remembers the state of the sheet being left, map or not, then closes the pane
            .RememberAndHideSelectionPane sh
            'Restores the entered sheet here too : SetActiveMap does it for map sheets on
            'SheetActivate, but it is skipped while MapDrawingInProgress
            .RestoreSelectionPane ActiveSheet
        Else
            cpSheetBeingAdded = False
        End If
    End If
    
'---- Unsets Active map : attributes saved, watch stopped. Its windows are the guard's business
'     (coAppEvent_SheetActivate), no more UnSetActiveMap's
If Not .ActiveMap Is Nothing Then
        If sh.CodeName = .ActiveMap.SheetCodeName Then .UnSetActiveMap sh
    End If

    End With

    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mxAppEventsManager.coAppEvent_SheetDeactivate", Err.Description, Erl

End Sub

'------------------------------------------------
'-- Purpose       : Guards each map's backup against the user : a change on a map sheet that touched the
'                   reserved rows or moved them (mxMapBackupSheet>IsBackupEndangered) is undone at once,
'                   and the user told why. Everything else on the sheet stays the user's
'-- Prerequisites : ThisWorkbook.Maps ; every backup write runs events off (gpcEventsSuspension in the
'                   writers of mxMapBackupSheet) : a change of the reserved rows reaching this handler is the user's
'-- Invoked       : Excel Application.SheetChange event
'-- Args          : sh     - the changed sheet
'                   Target - the changed range
'-- N.B           : Application.Undo reverts the user's last action only while no macro has written a cell
'                   since : nothing here writes before it. It runs events off, or it would come back here.
'                   A map being drawn has no backup yet (MapDrawingInProgress)
'-- N.B           : events off do not stop an event already queued by the user's action, as in a
'                   cut-paste : that echo is recognised and let through (Me>IsEchoOfLastUndo)
'------------------------------------------------
Private Sub coAppEvent_SheetChange(ByVal sh As Object, ByVal Target As Range)

    On Error GoTo ErrH:

Dim mxMp        As mxMap
Dim oEventsOff  As gpcEventsSuspension
Dim bUndoing    As Boolean
Dim bEcho       As Boolean

'---- The echo of the guard's own last undo goes through ; the snapshot lives one call, whatever the call
    bEcho = IsEchoOfLastUndo(sh, Target)
    ForgetLastUndo
    If bEcho Then Exit Sub

    If cpBackupGuardSuspended Then Exit Sub

    With ThisWorkbook.Maps

    If Not .MapsSheets.IsAMapSheet(sh.CodeName) Then Exit Sub
    If .MapDrawingInProgress Then Exit Sub
    Set mxMp = .MapForSheet(sh)
    If mxMp Is Nothing Then Exit Sub
    If Not mxMp.MapBackupSheet.IsBackupEndangered(Target) Then Exit Sub

'---- Undoes the user's action, events off : the undo is a change too
    bUndoing = True
    Set oEventsOff = New gpcEventsSuspension
    Application.Undo
    Set oEventsOff = Nothing
    bUndoing = False
    RememberLastUndo sh, Target 'its echo, if any, is the very next call

    MsgBox .MapsLocalizer.GetText("MBX_USRWARNG_MSG_TEXT_BACKUPCHANGEUNDONE"), vbExclamation, _
           .MapsLocalizer.GetText("MBX_USRWARNG_MSG_TITL_BACKUPGUARD")

    End With

    Exit Sub

ErrH:
    Dim lErrN As Long, sErrSrc As String, sErrDesc As String, lErrLine As Long
    lErrN = Err.Number: sErrSrc = Err.Source: sErrDesc = Err.Description: lErrLine = Erl
    '-- an action Excel could not undo : the user is told the backup may be damaged, then the error shown
    If bUndoing Then _
        MsgBox ThisWorkbook.Maps.MapsLocalizer.GetText("MBX_USRWARNG_MSG_TEXT_BACKUPCHANGENOTUNDONE"), vbCritical, _
               ThisWorkbook.Maps.MapsLocalizer.GetText("MBX_USRWARNG_MSG_TITL_BACKUPGUARD")
    fmodErrors_DisplayError lErrN, sErrSrc, "mxAppEventsManager.coAppEvent_SheetChange", sErrDesc, lErrLine

End Sub

'------------------------------------------------
'-- Purpose       : Reminder only : sheet deletion from the contextual menu is
'                   handled in mmodCustomMenus (the 'Ply' XML contextual menu is customized).
'-- Prerequisites : none
'-- Invoked       : Excel Application.SheetBeforeDelete event
'-- Args          : sh - the sheet about to be deleted
'-- N.B.          : this event fires for every sheet of every open workbook ; MapForSheet matches on
'                   the <workbook identity, codename> pair, so cross-workbook homonyms are safe, and
'                   RemoveMap on Nothing is a no-op - whichever cleanup runs second (RCbCustomizedDelete's
'                   orphan sweep) finds nothing left to do
'------------------------------------------------
Private Sub coAppEvent_SheetBeforeDelete(ByVal sh As Object)

    On Error GoTo ErrH:

'---- Releases the map bound to this sheet, whatever deleted it, insuring that the whole map object graph does not leak.
'     ReleaseMap is purely in-memory - it reads no cell and touches no shape - so running it
'     while the sheet still exists is safe, and safer than the reverse.
    If TypeName(sh) = "Worksheet" Then
        ThisWorkbook.Maps.RemoveMap ThisWorkbook.Maps.MapForSheet(sh)
        
'---- A translation matrix draft deleted by hand rather than discarded : nothing was written for it, the
'     editing state goes, and the ribbon follows at the next sheet activation
        ThisWorkbook.Maps.MapsTranslationAuthoring.ReleaseDraftOnDelete sh
    
    End If
    
    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mxAppEventsManager.coAppEvent_SheetBeforeDelete", Err.Description, Erl

End Sub


'----------------------------------------------------------
' Methods
'----------------------------------------------------------

'------------------------------------------------
'-- Purpose       : Puts a workbook's maps in their saved state : the active map's attributes written and
'                   its watcher suspended, then every free map sheet protected, with its notice
'-- Prerequisites : ThisWorkbook.Maps set
'-- Invoked       : Me>coAppEvent_WorkbookBeforeSave
'-- Args          : wb - the workbook about to be saved
'-- N.B           : only the sheets protected here are listed (ccSheetsProtectedForSave) and freed after :
'                   a map the user protected on purpose (ribbon, watcher off) stays protected
'-- N.B           : the watcher is suspended because putting and removing the notice is a programmatic shape change on a live map
'------------------------------------------------
Private Sub BeginSaveProtection(ByVal wb As Workbook)

    On Error GoTo ErrH:

    With ThisWorkbook.Maps

        Set coWatchSuspendedMap = Nothing
        If Not .ActiveMap Is Nothing Then
            If Not .ActiveMap.MapSheet Is Nothing Then
                If .ActiveMap.MapSheet.Parent Is wb Then
                    .ActiveMap.MapShapes.SaveMapShapesAttributesTable
                    .ActiveMap.MapShapes.MapShapesEventsWatch.SuspendWatching
                    Set coWatchSuspendedMap = .ActiveMap
                End If
            End If
        End If

        Set ccSheetsProtectedForSave = New Collection
        .SetWorkbookMapsProtection wb, True, ccSheetsProtectedForSave

    End With

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxAppEventsManager.BeginSaveProtection", Err.Description, Erl

End Sub

'------------------------------------------------
'-- Purpose       : Back to the working state after a save : the sheets BeginSaveProtection protected are
'                   freed, the watcher resumes, and a successful save leaves the workbook clean
'-- Prerequisites : none - tolerates a save that began nothing
'-- Invoked       : Me>coAppEvent_WorkbookAfterSave, >coAppEvent_WorkbookBeforeSave
'-- Args          : wb     - the workbook saved
'                   bSaved - the save went through
'-- N.B           : freeing the maps marks the workbook modified ; after a successful save, Saved is set
'                   back, or Excel would ask again at close for a save the user just made
'-- N.B           : the watcher resumes without a geometry refresh : the notice is no map shape, and the
'                   map shapes did not move
'------------------------------------------------
Private Sub EndSaveProtection(ByVal wb As Workbook, ByVal bSaved As Boolean)

    On Error GoTo ErrH:

Dim oSheet As Worksheet

    If Not ccSheetsProtectedForSave Is Nothing Then
        For Each oSheet In ccSheetsProtectedForSave
            ThisWorkbook.Maps.MapsSheets.UnprotectSheet oSheet
        Next oSheet
        Set ccSheetsProtectedForSave = Nothing
    End If

    If Not coWatchSuspendedMap Is Nothing Then
        coWatchSuspendedMap.MapShapes.MapShapesEventsWatch.ResumeWatching False
        Set coWatchSuspendedMap = Nothing
    End If

    If bSaved Then wb.Saved = True

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxAppEventsManager.EndSaveProtection", Err.Description, Erl

End Sub

'------------------------------------------------
'-- Purpose       : Whether a workbook holds at least one map sheet
'-- Prerequisites : ThisWorkbook.Maps set
'-- Invoked       : Me>coAppEvent_WorkbookBeforeClose, >coAppEvent_WorkbookBeforeSave
'-- Args          : wb - the workbook
'------------------------------------------------
Private Function WorkbookHasMaps(ByVal wb As Workbook) As Boolean

    On Error GoTo ErrH:

Dim oSheet As Object

    For Each oSheet In wb.Sheets
        If ThisWorkbook.Maps.MapsSheets.IsAMapSheet(oSheet.CodeName) Then
            WorkbookHasMaps = True
            Exit Function
        End If
    Next oSheet

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxAppEventsManager.WorkbookHasMaps", Err.Description, Erl

End Function

'------------------------------------------------
'-- Purpose       : True when a change is the echo of the backup guard's own last undo : same sheet,
'                   same address, and the cells still hold what the undo left there
'-- Prerequisites : none
'-- Invoked       : Me>coAppEvent_SheetChange
'-- Args          : sh     - the changed sheet
'                   Target - the changed range
'-- Returns       : Boolean
'-- N.B           : a cut-paste raises two SheetChange, the source then the destination, the second
'                   already queued while the first runs. The undo of a cut from the reserved rows moves
'                   the cells back, and the queued Target follows them : undoing it again would redo the
'                   cut. The values tell this echo from the user typing again in the same cell
'------------------------------------------------
Private Function IsEchoOfLastUndo(ByVal sh As Object, ByVal Target As Range) As Boolean

    On Error GoTo ErrH:

    If coLastUndoSheet Is Nothing Then Exit Function
    If Not sh Is coLastUndoSheet Then Exit Function
    If Target.Address <> csLastUndoAddress Then Exit Function
    IsEchoOfLastUndo = AreSameValues(Target.Value2, cvLastUndoValues)

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxAppEventsManager.IsEchoOfLastUndo", Err.Description, Erl

End Function

'------------------------------------------------
'-- Purpose       : Snapshots the change the backup guard has just undone : its sheet, its address,
'                   and the values the undo left there (Me>IsEchoOfLastUndo)
'-- Prerequisites : none
'-- Invoked       : Me>coAppEvent_SheetChange
'-- Args          : sh     - the changed sheet
'                   Target - the range undone
'-- N.B           : one area and clECHO_MAXCELLS cells at most, else no snapshot : whole rows or columns
'                   raise no echo, and a million-cell snapshot is slow
'------------------------------------------------
Private Sub RememberLastUndo(ByVal sh As Object, ByVal Target As Range)

    On Error GoTo ErrH:

    ForgetLastUndo
    If Target.Areas.Count > 1 Then Exit Sub
    If Target.CountLarge > clECHO_MAXCELLS Then Exit Sub

    Set coLastUndoSheet = sh
    csLastUndoAddress = Target.Address
    cvLastUndoValues = Target.Value2

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxAppEventsManager.RememberLastUndo", Err.Description, Erl

End Sub

'------------------------------------------------
'-- Purpose       : Drops the snapshot of the last change undone : it lives one SheetChange, whatever that change
'-- Prerequisites : none
'-- Invoked       : Me>coAppEvent_SheetChange, >RememberLastUndo
'-- Args          : none
'------------------------------------------------
Private Sub ForgetLastUndo()

    Set coLastUndoSheet = Nothing
    csLastUndoAddress = vbNullString
    cvLastUndoValues = Empty

End Sub

'------------------------------------------------
'-- Purpose       : True when two Value2 reads hold the same values, cell for cell : two single values,
'                   or two 2D arrays of the same bounds
'-- Prerequisites : none
'-- Invoked       : Me>IsEchoOfLastUndo
'-- Args          : vA, vB - the two reads
'-- Returns       : Boolean
'------------------------------------------------
Private Function AreSameValues(ByVal vA As Variant, ByVal vB As Variant) As Boolean

    On Error GoTo ErrH:

Dim i   As Long
Dim j   As Long

    If IsArray(vA) <> IsArray(vB) Then Exit Function

    If Not IsArray(vA) Then
        AreSameValues = IsSameCellValue(vA, vB)
        Exit Function
    End If

    If LBound(vA, 1) <> LBound(vB, 1) Or UBound(vA, 1) <> UBound(vB, 1) Then Exit Function
    If LBound(vA, 2) <> LBound(vB, 2) Or UBound(vA, 2) <> UBound(vB, 2) Then Exit Function
    For i = LBound(vA, 1) To UBound(vA, 1)
        For j = LBound(vA, 2) To UBound(vA, 2)
            If Not IsSameCellValue(vA(i, j), vB(i, j)) Then Exit Function
        Next j
    Next i
    AreSameValues = True

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxAppEventsManager.AreSameValues", Err.Description, Erl

End Function

'------------------------------------------------
'-- Purpose       : True when two cell values are the same, type included (1 and "1" differ)
'-- Prerequisites : none
'-- Invoked       : Me>AreSameValues
'-- Args          : vA, vB - the two values
'-- Returns       : Boolean
'-- N.B           : an error value is never equal, not even to itself : the conservative side, the
'                   change is then guarded
'------------------------------------------------
Private Function IsSameCellValue(ByVal vA As Variant, ByVal vB As Variant) As Boolean

    On Error GoTo ErrH:

    If VarType(vA) <> VarType(vB) Then Exit Function
    If IsError(vA) Then Exit Function
    IsSameCellValue = (vA = vB)

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxAppEventsManager.IsSameCellValue", Err.Description, Erl

End Function


'----------------------------------------------------------
' Events (Class)
'----------------------------------------------------------

Private Sub Class_Initialize()
    Set coAppEvent = Application
End Sub




