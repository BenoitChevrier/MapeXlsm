Attribute VB_Name = "mmodCustomRibbon"
'******************************************************************************
' MapeXlsm project - (c) B. Chevrier
' SPDX-License-Identifier: LicenseRef-MapeXlsm-1.1
' Licensed under the MapeXlsm License 1.1
' https://mapexlsm.fr/licence
' Third-party notices : see the NOTICE file
'******************************************************************************

'------------------------------------------------------------------------------
'
' Module name   : mmodCustomRibbon
' Purpose       : ribbon controls callbacks and dynamic menus constructors
' Depends on    : fmodArraysFunctions, mxMaps, mxMap, mxMapSourceSheet, mxUForm, mxSector, mxSectorShape, mxAppEventsManager
'
'------------------------------------------------------------------------------


'--------------------------------------
' Methods
'--------------------------------------
' N.B: Ribbon callbacks pattern is RCb<Control><Event>
'      Each control exposes onAction, get{Label,Visible,Enabled,Screentip,Supertip,Image,Pressed,Item*} as needed
'      Only controls names, shared procs and menu-builder procs are listed here
'
'-- Ribbon callbacks and methods
' RCbRibbonOnLoad / RibbonPointerLoad / RefreshRibbon / RefreshControl          : ribbon pointer + invalidation
' RibbonPointerSave / RibbonPointerForget / RibbonPointerVariable               : ribbon pointer kept in the process environment
' GetEnabled / SetControlsEnabled                                               : controls enabled-state tag
'
'
'--  MapTab tab callbacks and methods
' GetMapTabLabel / GetVisible                                                   : getLabel / getVisible for MapTab
' DisplayMapeXlsmTab / HideMapeXlsmTab                                          : shows / hides the MapTab
'
'
'-- Controls callbacks (RCb<Control><Event>) and methods by group
' grNewMapSource      : btShowMapSourceExample, btImportSvgToSource, _
'                       btControlMapSource, btTestMapDrawing, _
'                       btFinalizeMapSource, btFinalizeMapSourceToProductLib, _
'                       btDiscardTranslationMatrix, btAddTranslationMatrix      : new map source sheet
' grNewGroupsList     : btPickGroupsTaxonomyNode, btControlGroupsList, _
'                       btAddGroupsListToLibrary                                : new groups list
' grNewMap            : btNewMapSheet                                           : new map sheet
' grLibrary           : mnLibraries (dmOpenLibrary, btAddLibraryFolder, _
'                       dmRemoveLibraryFolder), btHandleMapSources, _
'                       btHandleGroupsLists, btHideLibrary, btSaveLibrary, _
'                       ActiveSheetLibrary / IsLibrarySheetActive               : libraries, sources and groups lists
' grDShapesHandling   : btGroupsModification, btDataModify, _
'                       btDataSetArrayUpdate                                    : data handling
' grMapFormatting     : btShowUfFormatting, btSaveShapesAttributes, _
'                       btShowUfReloadShapesAttributes                          : show / save / reload shapes attributes
' grMapSelection      : btSelectionHide, btSelectionShow, DynMenuBySect, _
'                       DynMenuByLvl, DynMenuByRepType, _
'                       tgSelectionPane, SetMapItemVisible                      : selection buttons and menus
'                       InvalidateSelectionPaneControl                          : the pane button follows the pane
' grMapGrouping       : btGroupMap, btUngroupMap                                : group / ungroup map
' grMapLayout         : ddMapLayoutPaperSize, tgMapLayoutOrientation, _
'                       ddMapLayoutLegendPos, btMapLayoutLegendRelayout         : layout controls
'                       InvalidateMapLayoutControls / InvalidateLegendControls  : targeted invalidation
'                       GetLegendPosItemID / GetLegendPosItemI18nKey            : lookup helpers

' grMxLanguage        : ddMxLanguage, ddMapLanguage, _
'                       btFinalizeLocalizedStrings                              : language controls
'                       ActiveMapLanguage / GetMxLanguageItemID / _
'                       GetMxLanguageItemI18nKey                                : lookup helpers


'-- Developer tab callbacks (dev build only)
' grpMapeXlsmDoc      : btShowLocalizedStrings, btToggleLibraries, btnDevDoc, _
'                       tgShapesEventsWatch                                     : dev tools
'
'-- Repurposed built-in command
' PageSetupPageDialog : RCbPageSetupDialog                                      : detects a paper / orientation change
'
'-- Contextual tabs callbacks
' MyChartChangeType / MyChartEditDataSource                                     : onAction for contextual tabs
'
'-- Dynamic-menu XML builders
' SelectionBy                                                                   : shared onAction for the selection menus
' SelectBySect/ByLvl/ByTypeXMLBuilder                                           : build a menu's dynamic XML
' OpenMenu / CloseMenu / AddSeparator / AddLeafGallery / _
'  AddGroupMenuButtons / AddLvlMenuButtons / AddLeafButtons / _
'  MakeGallery / MakeButton / CreateAttribute                                   : XML-fragment wrappers
' GetSectLabel / GetSectChildren  / GetText                                     : menu-data & text helpers
'--------------------------------------

Option Explicit

'----- Module variables
Private moRibbon                                        As Object 'IRibbonUI
Private mavSelection()
Private msCurrentTabTag                                 As String
Private msControlsEnabledTag                            As String
Private mbEnabled                                       As Boolean
Private miSeparatorInc                                  As Integer
Private miMenuSelectionOption                           As Integer
Private mbUserWatchSuspended                            As Boolean 'dev watch suspension (tgShapesEventsWatch) : holds for the session

'Fragment store for the dynamic-menu builders
Private masMenuFrags()                                  As String
Private mlMenuFragCount                                 As Long

'Above this children count, a leaf gallery is replaced by one "detailed selection" entry
Private Const clMENU_LEAFGALLERY_MAX                    As Long = 50

'----- Module constants
Private Enum meCTL_CSTMNU_BTNOPTNS
    meCTL_CSTMNU_BTNOPTN_SLCTBYSECT = 1
    meCTL_CSTMNU_BTNOPTN_SLCTBYLEVL
End Enum
Private Const msMAPTAG                                  As String = "MapTab"
Private Const msGEN_SPLITTER_UNDERSCORE                 As String = "_"

'Name prefix of the process environment variable keeping the ribbon pointer (+ the add-in file name)
Private Const msRIBBONPOINTER_ENVVAR                    As String = "MAPEXLSM_RIBBONPOINTER_"

Private Const msCTL_PRFIXS_CMDBTN_SLCTBYSECT            As String = "btnSect"
Private Const msCTL_PRFIXS_CMDBTN_SLCTBYSECT_SSHP       As String = "btnSectSShp"
Private Const msCTL_PRFIXS_CMDBTN_SLCTBYSECT_DSHP       As String = "btnSectDShp"
Private Const msCTL_PRFIXS_CMDBTN_SLCTBYSECT_BOTH       As String = "btnSectBoth"
Private Const msCTL_PRFIXS_CMDBTN_SLCTBYSECT_SSHPDOWN   As String = "btnSectSShpDown"
Private Const msCTL_PRFIXS_CMDBTN_SLCTBYSECT_DSHPDOWN   As String = "btnSectDShpDown"
Private Const msCTL_PRFIXS_CMDBTN_SLCTBYSECT_BOTHDOWN   As String = "btnSectBothDown"

Private Const msCTL_PRFIXS_CMDBTN_SLCTBYLVEL            As String = "btnLevl"
Private Const msCTL_PRFIXS_CMDBTN_SLCTBYLVEL_SSHP       As String = "btnLevlSShp"
Private Const msCTL_PRFIXS_CMDBTN_SLCTBYLVEL_DSHP       As String = "btnLevlDShp"
Private Const msCTL_PRFIXS_CMDBTN_SLCTBYLVEL_BOTH       As String = "btnLevlBoth"
Private Const msCTL_PRFIXS_CMDBTN_SLCTBYLVEL_SSHPDOWN   As String = "btnLevlSShpDown"
Private Const msCTL_PRFIXS_CMDBTN_SLCTBYLVEL_DSHPDOWN   As String = "btnLevlDShpDown"
Private Const msCTL_PRFIXS_CMDBTN_SLCTBYLVEL_BOTHDOWN   As String = "btnLevlBothDown"

Private Const msCTL_PRFIXS_CMDBTN_SLCTBYTYPE_ALL        As String = "btnType"
Private Const msCTL_PRFIXS_CMDBTN_SLCTGCODED            As String = "btnGcod"
Private Const msCTL_PRFIXS_CMDBTN_SLCTWATERS            As String = "btnWatr"

Private Const msCTL_PRFIXS_CMDBTN_OPENLIB               As String = "btOpenLib"  'Id prefix of the "Open a library" items
Private Const msCTL_PRFIXS_CMDBTN_RMVLIBFLDR            As String = "btRmLibFld" 'Id prefix of the "Remove a folder" items

'----- Module imported functions
#If Mac Then
    ' RtlMoveMemory and the process environment API are Windows-only ; the ribbon-pointer recovery is #If Mac-guarded off below.
#ElseIf VBA7 Then
    Private Declare PtrSafe Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByRef lpDest As Any, ByRef lpSource As Any, ByVal length As Long)
    Private Declare PtrSafe Function SetEnvironmentVariable Lib "kernel32" Alias "SetEnvironmentVariableW" (ByVal lpName As LongPtr, ByVal lpValue As LongPtr) As Long
    Private Declare PtrSafe Function GetEnvironmentVariable Lib "kernel32" Alias "GetEnvironmentVariableW" (ByVal lpName As LongPtr, ByVal lpBuffer As LongPtr, ByVal nSize As Long) As Long
#Else
    Private Declare Sub CopyMemory Lib "kernel32" Alias "RtlMoveMemory" (ByRef lpDest As Any, ByRef lpSource As Any, ByVal length As Long)
    Private Declare Function SetEnvironmentVariable Lib "kernel32" Alias "SetEnvironmentVariableW" (ByVal lpName As Long, ByVal lpValue As Long) As Long
    Private Declare Function GetEnvironmentVariable Lib "kernel32" Alias "GetEnvironmentVariableW" (ByVal lpName As Long, ByVal lpBuffer As Long, ByVal nSize As Long) As Long
#End If


'----------------------------------------------------------
' Callbacks and functions for custom ribbon object
'----------------------------------------------------------

'--------------------------
' Generic ribbon callbacks
'--------------------------

'----------------------------------------------------------
'-- Purpose       : Callback for customUI.onLoad
'-- Prerequisites : none
'-- Invoked       : at xlam module loading
'-- Args          : custom ribbon
'----------------------------------------------------------
Private Sub RCbRibbonOnLoad(oRibbon As IRibbonUI)
    On Error GoTo ErrH:
    With ThisWorkbook
    If .Maps Is Nothing Then Set .Maps = New mxMaps
'---- Keeps the ribbon pointer out of reach of a VBA reset, for RibbonPointerLoad
    Set moRibbon = oRibbon
    RibbonPointerSave CStr(ObjPtr(moRibbon))
'---- Displays ribbon on workbook opening
    ' Placed here because RibbonOnLoad only occurs after workbook_open and after appevent_workbookActivate
    If Not ActiveSheet Is Nothing Then
        If .Maps Is Nothing Then
            Set .Maps = New mxMaps
        End If
        With .Maps
        '-- the add-in turned on after a workbook of maps was opened : no WorkbookActivate has freed its sheets,
        '   and a map cannot load on a protected one. Whatever the active sheet : the next one may hold a map
        If Not ActiveWorkbook Is Nothing Then .SetWorkbookMapsProtection ActiveWorkbook, False
        Select Case True
            Case .MapsSheets.IsAMapSheet(ActiveSheet.CodeName)
                'In case the add-in is opened after a workbook MapeXlsm map project
                ' This line is here because ActiveSheet is one of the add-in sheets when the add-in opens
                If .ActiveMap Is Nothing Then .SetActiveMap
                DisplayMapeXlsmTab
            Case .MapsSheets.IsAProcessedMapSourceSheet(ActiveSheet)
                DisplayMapeXlsmTab
            Case Else
                DisplayMapeXlsmTab 'HideMapeXlsmTab
        End Select
        End With
    Else
        DisplayMapeXlsmTab
    End If
    End With
    Exit Sub
ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mmodCustomRibbon.RCbRibbonOnLoad", Err.Description, Erl
End Sub

'----------------------------------------------------------
'-- Purpose       : Rebuilds moRibbon after a VBA reset, from the pointer kept in the process environment
'-- Prerequisites : the pointer was kept by RCbRibbonOnLoad (Me>RibbonPointerSave)
'-- Invoked       : Me>DisplayMapeXlsmTab, >HideMapeXlsmTab, >RCbGetVisible
'-- Args          : none
'----------------------------------------------------------
Private Sub RibbonPointerLoad()
    On Error GoTo ErrH:
    If Not moRibbon Is Nothing Then Exit Sub
#If Mac Then
    '-- RtlMoveMemory is Windows-only : an IRibbonUI cannot be rebuilt from a raw pointer on Mac.
    '   moRibbon stays Nothing until the next natural onLoad ; every caller already guards on Nothing.
#Else
    #If VBA7 Then
    Dim lPointer As LongPtr
    #Else
    Dim lPointer As Long
    #End If
    Dim sName As String
    Dim sBuffer As String
    Dim lLength As Long
    sName = RibbonPointerVariable()
    sBuffer = String$(32, vbNullChar)
    lLength = GetEnvironmentVariable(StrPtr(sName), StrPtr(sBuffer), Len(sBuffer))
    '-- 0 : no pointer kept ; >= Len(sBuffer) : not a pointer (the API then returns the size it would need)
    If lLength > 0 And lLength < Len(sBuffer) Then
        #If VBA7 Then
        lPointer = CLngPtr(Left$(sBuffer, lLength))
        #Else
        lPointer = CLng(Left$(sBuffer, lLength))
        #End If
        CopyMemory moRibbon, lPointer, LenB(lPointer)
    End If
#End If
    Exit Sub
ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mmodCustomRibbon.RibbonPointerLoad", Err.Description, Erl
End Sub

'----------------------------------------------------------
'-- Purpose       : Keeps the ribbon pointer in a variable of the Excel process environment
'-- Prerequisites : none
'-- Invoked       : Me>RCbRibbonOnLoad, >RibbonPointerForget
'-- Args          : sPointer - ObjPtr of the IRibbonUI, as a string ; "" removes the variable
'-- N.B           : the process is exactly the lifetime of the pointer. A variable of its
'                   environment survives a VBA reset, dies with Excel and is written into no
'                   file, so the add-in is never dirtied ; another Excel instance has its own.
'----------------------------------------------------------
Private Sub RibbonPointerSave(ByVal sPointer As String)
    On Error GoTo ErrH:
#If Mac Then
    '-- no process environment API : nothing is kept, RibbonPointerLoad never rebuilds on Mac
#Else
    Dim sName As String
    sName = RibbonPointerVariable()
    If Len(sPointer) = 0 Then
        SetEnvironmentVariable StrPtr(sName), 0     'a null value removes the variable
    Else
        SetEnvironmentVariable StrPtr(sName), StrPtr(sPointer)
    End If
#End If
    Exit Sub
ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mmodCustomRibbon.RibbonPointerSave", Err.Description, Erl
End Sub

'----------------------------------------------------------
'-- Purpose       : Forgets the ribbon pointer kept in the process environment
'-- Prerequisites : none
'-- Invoked       : ThisWorkbook>Workbook_BeforeClose
'-- Args          : none
'-- N.B           : the add-in can be closed and reopened in the same Excel process, and app
'                   events may run RibbonPointerLoad before the new onLoad : the variable must
'                   not still hold the IRibbonUI the closed add-in released.
'                   Teardown : reported, never raised - Excel must be allowed to close
'----------------------------------------------------------
Public Sub RibbonPointerForget()
    On Error GoTo ErrH:
    RibbonPointerSave vbNullString
    Exit Sub
ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mmodCustomRibbon.RibbonPointerForget", Err.Description, Erl
End Sub

'----------------------------------------------------------
'-- Purpose       : Name of the environment variable keeping the ribbon pointer
'-- Prerequisites : none
'-- Invoked       : Me>RibbonPointerLoad, >RibbonPointerSave
'-- Returns       : the prefix + the add-in file name
'-- N.B           : keyed on the file name : a dev and a user add-in loaded in the same Excel
'                   never rebuild each other's ribbon
'----------------------------------------------------------
Private Function RibbonPointerVariable() As String
    RibbonPointerVariable = msRIBBONPOINTER_ENVVAR & UCase$(ThisWorkbook.Name)
End Function

'----------------------------------------------------------
'-- Purpose       : Refreshes custom ribbon
'-- Prerequisites : moRibbon <> Nothing
'-- Invoked       : Me>DisplayMapeXlsmTab, >HideMapeXlsmTab
'-- Args          : sTag - the current-tab tag ("" hides the MapTab)
'----------------------------------------------------------
Private Sub RefreshRibbon(ByVal sTag As String)
    msCurrentTabTag = sTag
    InvalidateRibbon
End Sub

'----------------------------------------------------------
'-- Purpose       : Refreshes control passed in argument
'-- Prerequisites : moRIbbon <> Nothing
'-- Invoked       : Me>RCbSelectionHide, >RCbSelectionShow
'-- Args          : Is control enabled as boolean, control ID as string
'----------------------------------------------------------
Private Sub RefreshControl(bControlEnabled As Boolean, sControlID As String)
    mbEnabled = bControlEnabled
    InvalidateOneControl sControlID
End Sub

'----------------------------------------------------------
'-- Purpose       : Refreshes the whole ribbon, tolerating a dead IRibbonUI pointer
'-- Prerequisites : none
'-- Invoked       : Me (12 procedures)
'-- Args          : none
'-- N.B           : moRibbon survives as a non-Nothing but dead pointer when the add-in is
'                   re-saved or the VBA project is reset in a live session : Invalidate then
'                   raises 5. Dropping it makes every later call short-circuit on the
'                   Is Nothing guard - a cosmetic ribbon refresh must never break a
'                   functional path
'----------------------------------------------------------
Private Sub InvalidateRibbon()

    On Error GoTo ErrH:

    If moRibbon Is Nothing Then Exit Sub
    moRibbon.Invalidate

    Exit Sub

ErrH:
    Set moRibbon = Nothing      'dead pointer : drop it

End Sub

'----------------------------------------------------------
'-- Purpose       : Refreshes one ribbon control, tolerating a dead IRibbonUI pointer
'-- Prerequisites : none
'-- Invoked       : Me>InvalidateDataControls, >InvalidateLegendControls,
'                   >InvalidateMapLayoutControls, >InvalidateSelectionPaneControl, >RCbMapLanguage,
'                   >RCbMapLayoutOrientation, >RefreshControl
'-- Args          : sControlID - customUI id of the control to refresh
'----------------------------------------------------------
Private Sub InvalidateOneControl(ByVal sControlID As String)

    On Error GoTo ErrH:

    If moRibbon Is Nothing Then Exit Sub
    moRibbon.InvalidateControl sControlID

    Exit Sub

ErrH:
    Set moRibbon = Nothing      'dead pointer : drop it

End Sub

'----------------------------------------------------------
'-- Purpose       : Returns the enabled state of a control based on msControlsEnabledTag
'-- Prerequisites : msControlsEnabledTag is set
'-- Invoked       : customUI - shared getEnabled callback of 14 controls (getEnabled="GetEnabled" tag="10")
'-- Args          : IRibbonControl object, ByRef returnedVal as Boolean
'----------------------------------------------------------
Private Sub GetEnabled(control As IRibbonControl, ByRef returnedVal)
    If msControlsEnabledTag = vbNullString Then
        returnedVal = True
    Else
        Select Case msControlsEnabledTag
            Case "1": returnedVal = True   '"1" = controls enabled
            Case "0": returnedVal = False
        End Select
    End If
End Sub

'----------------------------------------------------------
'-- Purpose       : Sets the enabled state of controls based on a boolean argument
'-- Prerequisites : none
'-- Invoked       : ufFormatting2>UserForm_Activate, >UserForm_Terminate
'-- Args          : bYesNo as Boolean
'----------------------------------------------------------
Public Sub SetControlsEnabled(ByVal bYesNo As Boolean)
    If bYesNo Then msControlsEnabledTag = "1" Else msControlsEnabledTag = "0"
End Sub

'----------------------------------------------------------
'-- Purpose : Invalidates the data-dependent controls (after data choice / removal)
'----------------------------------------------------------
Public Sub InvalidateDataControls()
    InvalidateOneControl "btDataSetArrayUpdate"
    InvalidateOneControl "btGroupsModification"
    InvalidateOneControl "btShowUfFormatting"
    InvalidateOneControl "btSaveShapesAttributes"
    InvalidateOneControl "btShowUfReloadShapesAttributes"
End Sub

'----------------------------------------------------------
'-- Purpose : Invalidates MapLayout controls
'----------------------------------------------------------
Public Sub InvalidateMapLayoutControls()
    InvalidateOneControl "ddMapLayoutPaperSize"
    InvalidateOneControl "tgMapLayoutOrientation"
    InvalidateOneControl "ddMapLayoutLegendPos"
    InvalidateOneControl "btMapLayoutLegendRelayout"
End Sub

'----------------------------------------------------------
'-- Purpose : Invalidates Legends controls
'----------------------------------------------------------
Public Sub InvalidateLegendControls()
    InvalidateOneControl "ddMapLayoutLegendPos"
    InvalidateOneControl "btMapLayoutLegendRelayout"
End Sub

'----------------------------------------------------------
'-- Purpose : Invalidates the selection pane button : the pane also opens and closes without it (its own close box, a sheet switch)
'----------------------------------------------------------
Public Sub InvalidateSelectionPaneControl()
    InvalidateOneControl "tgSelectionPane"
End Sub


'----------------------------------------------------------
'-- Purpose       : Exposes the user-level watch suspension (ribbon toggle state).
'                   User suspension is durable ; the watch's own suspend counter is
'                   transient and legitimately zeroed by every StartWatching
'-- Invoked       : mxMapShapesEventsWatch>coCmdBrs_OnUpdate
'----------------------------------------------------------
Public Function UserWatchSuspended() As Boolean
    UserWatchSuspended = mbUserWatchSuspended
End Function

    
'--------------------------
' Callbacks for MapTab
'--------------------------

'--------------
' Tab : MapTab
'--------------
'Callback for MapTab getLabel
Private Sub RCbGetMapTabLabel(control As IRibbonControl, ByRef returnedVal)
    returnedVal = GetText("RBN_CSTRIBBN_CTL_LBEL_LCASELABEL")
End Sub

'Callback for MapTab getVisible
Private Sub RCbGetVisible(control As IRibbonControl, ByRef Visible)
    On Error GoTo ErrH:
    If control.Tag = msCurrentTabTag Then
        RibbonPointerLoad
        Visible = True
        If Not moRibbon Is Nothing Then
            If Not ThisWorkbook.Maps Is Nothing Then
                If Not ActiveSheet Is Nothing Then
                    If ThisWorkbook.Maps.MapsSheets.IsAMapeXlsmSheet(ActiveSheet.CodeName) Then
                        On Error Resume Next
                        moRibbon.ActivateTab msMAPTAG
                        On Error GoTo ErrH:
                    End If
                End If
            End If
        End If
    Else
        Visible = False
    End If
    Exit Sub
ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mmodCustomRibbon.RCbGetVisible", Err.Description, Erl
End Sub

'----------------------------------------------------------
'-- Purpose       : Shows "MapTab" tagged ribbon tab using Tag:=msMAPTAG
'-- Prerequisites : none
'-- Invoked       : 18 procedures in 7 modules : mxAppEventsManager (4), mxMaps (4), Me (2),
'                   mmodCustomMenus (2), ufFormatting2 (2), xdevSmokeTest (2), xdevUtils (2)
'-- Args          : none
'----------------------------------------------------------
Public Sub DisplayMapeXlsmTab()
    On Error GoTo ErrH:
    RibbonPointerLoad
    mbEnabled = False
    RefreshRibbon msMAPTAG
    Exit Sub
ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mmodCustomRibbon.DisplayMapeXlsmTab", Err.Description, Erl
End Sub

'----------------------------------------------------------
'-- Purpose       : Hides "MapTab" tagged ribbon tab using Tag:=""
'-- Prerequisites : none
'-- Invoked       : -
'-- Args          : none
'----------------------------------------------------------
Public Sub HideMapeXlsmTab()
    On Error GoTo ErrH:
    RibbonPointerLoad
    RefreshRibbon vbNullString
    Exit Sub
ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mmodCustomRibbon.HideMapeXlsmTab", Err.Description, Erl
End Sub


'--------------------------
' Group : grNewMap
'--------------------------

'--------------
' Group : grNewMap
'--------------
'Callback for grNewMap getVisible
Private Sub RCbNewMapGetVisible(control As IRibbonControl, ByRef returnedVal)
    On Error GoTo ErrH:
    returnedVal = Not IsLibrarySheetActive()
    Exit Sub
ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mmodCustomRibbon.RCbNewMapGetVisible", Err.Description, Erl
End Sub
'Callback for grNewMap getLabel
Private Sub RCbNewMapGetLabel(control As IRibbonControl, ByRef returnedVal)
    returnedVal = GetText("RBN_CSTRIBBN_CTL_LBEL_GRNEWMAP")
End Sub
'Callback for grNewMap getScreentip
Sub RCbNewMapGetScreentip(control As IRibbonControl, ByRef returnedVal)
    returnedVal = GetText("RBN_CSTRIBBN_CTL_SCTP_GRNEWMAP")
End Sub
'Callback for grNewMap getSupertip
Sub RCbNewMapGetSupertip(control As IRibbonControl, ByRef returnedVal)
    returnedVal = GetText("RBN_CSTRIBBN_CTL_SPTP_GRNEWMAP")
End Sub

'--------------
' Button : btNewMapSheet
'--------------
'Callback for btNewMapSheet onAction
Private Sub RCbNewMapSheet(IRControl As IRibbonControl)
    On Error GoTo ErrH:
    With ThisWorkbook
'---- Bootstraping
    '-- Initializes ThisWorkBook.Maps if necessary
    If .Maps Is Nothing Then Set .Maps = New mxMaps
    '-- Resets application events manager
    Set .AppEvtMngr = Nothing
    Set .AppEvtMngr = New mxAppEventsManager
'---- Adds new map sheet
    If Not ActiveWorkbook Is Nothing Then
        With .Maps
        '-- The new map leaves the current sheet : its windows are closed first, with the user's leave
            If Not .CloseUFormsBeforeLeaving Then Exit Sub
        '-- Adds the blank sheet, then hands it over : the type is not routed through
        '   MapSheetToAddType, SetNewSheet neutralizing the event for its own Add.
        '   This triggers application events : 1/AppEvent_WorkbookNewSheet 2/ AppEvent_SheetActivate 3/ AppEvent_SheetDeActivate
            .MapsSheets.SetNewSheet
            .AddNewMapSheet
        End With
    Else
        MsgBox GetText("RBN_CSTRIBBN_MSG_TEXT_AWKBOOKISREQUIRED"), vbExclamation
    End If
    End With
    Exit Sub
ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mmodCustomRibbon.RCbNewMapSheet", Err.Description, Erl
End Sub
'Callback for btNewMapSheet getLabel
Private Sub RCbNewMapSheetGetLabel(control As IRibbonControl, ByRef returnedVal)
    returnedVal = GetText("RBN_CSTRIBBN_CTL_LBEL_NEWMAPSHEET")
End Sub
'Callback for btNewMapSheet getScreentip
Private Sub RCbNewMapSheetGetScreentip(control As IRibbonControl, ByRef returnedVal)
    returnedVal = GetText("RBN_CSTRIBBN_CTL_SCTP_NEWMAPSHEET")
End Sub
'Callback for btNewMapSheet getSupertip
Private Sub RCbNewMapSheetGetSupertip(control As IRibbonControl, ByRef returnedVal)
    returnedVal = GetText("RBN_CSTRIBBN_CTL_SPTP_NEWMAPSHEET")
End Sub


'--------------------------
' Group : grLibrary
'--------------------------

'--------------
' Group : grLibrary
'--------------
'Callback for grLibrary getLabel
'-- N.B : the label names the role, and says "read-only" whenever nothing can be saved into the
'         library - the shipped ones in the User build, or a file locked elsewhere
Private Sub RCbLibraryGetLabel(control As IRibbonControl, ByRef returnedVal)
    On Error GoTo ErrH:
Dim oLibrary As mxMapsLibrary
Dim sLabel   As String
    Set oLibrary = ActiveSheetLibrary()
    If oLibrary Is Nothing Then
        returnedVal = GetText("RBN_CSTRIBBN_CTL_LBEL_GRLIBRARYHANDLING")
    Else
        Select Case oLibrary.Role
            Case peOBJ_MXTPES_LIBROLE_USER:      sLabel = GetText("RBN_CSTRIBBN_CTL_LBEL_GRLIBRARYUSER")
            Case peOBJ_MXTPES_LIBROLE_PRODUCT:   sLabel = GetText("RBN_CSTRIBBN_CTL_LBEL_GRLIBRARYPRODUCT")
            Case peOBJ_MXTPES_LIBROLE_REFERENCE: sLabel = GetText("RBN_CSTRIBBN_CTL_LBEL_GRLIBRARYREFERENCE")
            Case Else
                Err.Raise peERR_ERRHDL_CODENBR_LIBROLEUNKNOWN, "mmodCustomRibbon.RCbLibraryGetLabel", _
                    "Unknown library role " & oLibrary.Role & " : " & oLibrary.FullPath
        End Select
        If Not oLibrary.IsWritable Then _
            sLabel = ThisWorkbook.Maps.MapsLocalizer.GetTextWith("RBN_CSTRIBBN_CTL_LBEL_GRLIBRARYREADONLY", sLabel)
        returnedVal = sLabel
    End If
    Exit Sub
ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mmodCustomRibbon.RCbLibraryGetLabel", Err.Description, Erl
End Sub

'--------------
' Menu : mnLibraries
'--------------
'Callback for mnLibraries getLabel
Private Sub RCbLibrariesMenuGetLabel(control As IRibbonControl, ByRef returnedVal)
    returnedVal = GetText("RBN_CSTRIBBN_CTL_LBEL_LIBRARIESMENU")
End Sub
'Callback for mnLibraries getScreentip
Private Sub RCbLibrariesMenuGetScreentip(control As IRibbonControl, ByRef returnedVal)
    returnedVal = GetText("RBN_CSTRIBBN_CTL_SCTP_LIBRARIESMENU")
End Sub
'Callback for mnLibraries getSupertip
Private Sub RCbLibrariesMenuGetSupertip(control As IRibbonControl, ByRef returnedVal)
    returnedVal = GetText("RBN_CSTRIBBN_CTL_SPTP_LIBRARIESMENU")
End Sub

'--------------
' Dynamic menu : dmOpenLibrary
'--------------
'----------------------------------------------------------
'-- Purpose       : The content of the "Open a library" submenu : one item per user library the
'                   discovery found, or a single item for the default one when there is none yet
'-- Prerequisites : none
'-- Invoked       : customUI>dmOpenLibrary>getContent (rebuilt at every drop)
'-- Args          : control - the ribbon control ; content - out, the menu XML
'-- N.B           : user libraries only - the shipped ones are read-only. The full path travels in
'                   the tag ; an empty tag stands for the default library, minted when opened
'----------------------------------------------------------
Private Sub RCbOpenLibraryContent(control As IRibbonControl, ByRef content)
    On Error GoTo ErrH:
Dim cLibraries  As Collection
Dim oLibrary    As mxMapsLibrary
Dim sXml        As String
Dim lIndex      As Long
    sXml = "<menu xmlns=""http://schemas.microsoft.com/office/2006/01/customui"">"
    With ThisWorkbook.Maps.MapsLibraries
        If .Count = 0 Then .Refresh     'the findings are those of a discovery : make sure one ran
        Set cLibraries = .LibrariesOfRole(peOBJ_MXTPES_LIBROLE_USER)
    End With
    If cLibraries.Count = 0 Then
        sXml = sXml & vbCrLf & "<button " & _
               CreateAttribute("id", msCTL_PRFIXS_CMDBTN_OPENLIB & "Default") & " " & _
               CreateAttribute("label", GetText("RBN_CSTRIBBN_CTL_LBEL_DEFAULTLIBRARY")) & " " & _
               CreateAttribute("tag", vbNullString) & " " & _
               CreateAttribute("onAction", "RCbOpenLibrary") & "/>"
    Else
        For Each oLibrary In cLibraries
            sXml = sXml & vbCrLf & "<button " & _
                   CreateAttribute("id", msCTL_PRFIXS_CMDBTN_OPENLIB & CStr(lIndex)) & " " & _
                   CreateAttribute("label", oLibrary.FileName & "  (" & oLibrary.Folder & ")") & " " & _
                   CreateAttribute("tag", oLibrary.FullPath) & " " & _
                   CreateAttribute("onAction", "RCbOpenLibrary") & "/>"
            lIndex = lIndex + 1
        Next oLibrary
    End If
    content = CloseMenu(sXml)
    Exit Sub
ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mmodCustomRibbon.RCbOpenLibraryContent", Err.Description, Erl
End Sub
'Callback for the dmOpenLibrary items onAction
Private Sub RCbOpenLibrary(control As IRibbonControl)
    On Error GoTo ErrH:
    With ThisWorkbook.Maps
        .MapsLibraries.ShowLibraryForEditing control.Tag
        MsgBox .MapsLocalizer.GetText("RBN_CSTRIBBN_MSG_TEXT_LIBRARYEDIT"), vbInformation, _
               .MapsLocalizer.GetText("RBN_CSTRIBBN_MSG_TITL_LIBRARYEDIT")
    End With
    Exit Sub
ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mmodCustomRibbon.RCbOpenLibrary", Err.Description, Erl
End Sub
'Callback for dmOpenLibrary getLabel
Private Sub RCbOpenLibraryGetLabel(control As IRibbonControl, ByRef returnedVal)
    returnedVal = GetText("RBN_CSTRIBBN_CTL_LBEL_OPENLIBRARY")
End Sub
'Callback for dmOpenLibrary getSupertip
Private Sub RCbOpenLibraryGetSupertip(control As IRibbonControl, ByRef returnedVal)
    returnedVal = GetText("RBN_CSTRIBBN_CTL_SPTP_OPENLIBRARY")
End Sub

'--------------
' Button : btAddLibraryFolder
'--------------
'Callback for btAddLibraryFolder onAction
Private Sub RCbAddLibraryFolder(control As IRibbonControl)
    On Error GoTo ErrH:
Dim sFolder     As String
Dim sConflicts  As String
    sFolder = PickLibraryFolder()
    If Len(sFolder) = 0 Then Exit Sub
    With ThisWorkbook.Maps
        If Not .CloseUFormsBeforeLeaving Then Exit Sub    'the library shown leaves the current sheet
        If .MapsLibraries.AddRegisteredFolder(sFolder, sConflicts) Then 'Registers a folder where libraries are to be looked for
            MsgBox .MapsLocalizer.GetText("RBN_CSTRIBBN_MSG_TEXT_LIBFOLDERADDED"), vbInformation, _
                   .MapsLocalizer.GetText("RBN_CSTRIBBN_MSG_TITL_LIBFOLDERS")
        ' a folder holding a second copy of a shipped library is refused before anything
        ' is written (mxMapsLibraries>AddRegisteredFolder) : the files in cause are named
        ElseIf Len(sConflicts) > 0 Then
            MsgBox .MapsLocalizer.GetText("RBN_CSTRIBBN_MSG_TEXT_LIBFOLDERCONFLICT") & vbNewLine & sConflicts, _
                   vbExclamation, .MapsLocalizer.GetText("RBN_CSTRIBBN_MSG_TITL_LIBFOLDERS")
        Else
            MsgBox .MapsLocalizer.GetText("RBN_CSTRIBBN_MSG_TEXT_LIBFOLDERKNOWN"), vbInformation, _
                   .MapsLocalizer.GetText("RBN_CSTRIBBN_MSG_TITL_LIBFOLDERS")
        End If
    End With
    Exit Sub
ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mmodCustomRibbon.RCbAddLibraryFolder", Err.Description, Erl
End Sub
'Callback for btAddLibraryFolder getLabel
Private Sub RCbAddLibraryFolderGetLabel(control As IRibbonControl, ByRef returnedVal)
    returnedVal = GetText("RBN_CSTRIBBN_CTL_LBEL_ADDLIBRARYFOLDER")
End Sub
'Callback for btAddLibraryFolder getSupertip
Private Sub RCbAddLibraryFolderGetSupertip(control As IRibbonControl, ByRef returnedVal)
    returnedVal = GetText("RBN_CSTRIBBN_CTL_SPTP_ADDLIBRARYFOLDER")
End Sub

'--------------
' Button : dmRemoveLibraryFolder
'--------------
'Callback for dmRemoveLibraryFolder getContent
Private Sub RCbRemoveLibraryFolderContent(control As IRibbonControl, ByRef content)
    On Error GoTo ErrH:
Dim vFolders    As Variant
Dim sXml        As String
Dim lIndex      As Long
'---- Builds the content of the "Remove a folder" submenu : one button per folder the user registered, or one disabled line when there is none
    sXml = "<menu xmlns=""http://schemas.microsoft.com/office/2006/01/customui"">"
    vFolders = ThisWorkbook.Maps.MapsLibraries.UserRegisteredFolders
    If IsArray(vFolders) Then
    ' the ids are a prefix and an index - always valid ; the path travels in the tag,
    ' escaped by CreateAttribute and handed back intact by the ribbon.
        For lIndex = LBound(vFolders) To UBound(vFolders)
            sXml = sXml & vbCrLf & "<button " & _
                   CreateAttribute("id", msCTL_PRFIXS_CMDBTN_RMVLIBFLDR & CStr(lIndex)) & " " & _
                   CreateAttribute("label", CStr(vFolders(lIndex))) & " " & _
                   CreateAttribute("tag", CStr(vFolders(lIndex))) & " " & _
                   CreateAttribute("onAction", "RCbRemoveLibraryFolder") & "/>"
        Next lIndex
    Else
        sXml = sXml & vbCrLf & "<button " & _
               CreateAttribute("id", msCTL_PRFIXS_CMDBTN_RMVLIBFLDR & "None") & " " & _
               CreateAttribute("label", GetText("RBN_CSTRIBBN_CTL_LBEL_NOFOLDERREGISTERED")) & " " & _
               CreateAttribute("enabled", "false") & "/>"
    End If
    content = CloseMenu(sXml)
    Exit Sub
ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mmodCustomRibbon.RCbRemoveLibraryFolderContent", Err.Description, Erl
End Sub
'Callback for dmRemoveLibraryFolder getLabel
Private Sub RCbRemoveLibraryFolderGetLabel(control As IRibbonControl, ByRef returnedVal)
    returnedVal = GetText("RBN_CSTRIBBN_CTL_LBEL_REMOVELIBRARYFOLDER")
End Sub
'Callback for dmRemoveLibraryFolder getSupertip
Private Sub RCbRemoveLibraryFolderGetSupertip(control As IRibbonControl, ByRef returnedVal)
    returnedVal = GetText("RBN_CSTRIBBN_CTL_SPTP_REMOVELIBRARYFOLDER")
End Sub
'Callback for the buttons built by Me>RCbRemoveLibraryFolderContent
Private Sub RCbRemoveLibraryFolder(control As IRibbonControl)
    On Error GoTo ErrH:
    With ThisWorkbook.Maps
        If .MapsLibraries.RemoveRegisteredFolder(control.Tag) Then _
            MsgBox .MapsLocalizer.GetText("RBN_CSTRIBBN_MSG_TEXT_LIBFOLDERREMOVED"), vbInformation, _
                   .MapsLocalizer.GetText("RBN_CSTRIBBN_MSG_TITL_LIBFOLDERS")
    End With
    Exit Sub
ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mmodCustomRibbon.RCbRemoveLibraryFolder", Err.Description, Erl
End Sub
'----------------------------------------------------------
'-- Purpose       : Asks the user for a folder to register as a library location
'-- Prerequisites : none
'-- Invoked       : Me>RCbAddLibraryFolder
'-- Args          : none
'-- Returns       : the picked folder, "" when the user cancelled
'-- N.B           : moved from ufMapeXlsmObjects with the library commands.
'                   Opens on the default user library folder - where a second library is most
'                   likely to sit. LibraryByRole is called with bCreateIfMissing:=False :
'                   opening a folder picker must not mint a library file as a side effect.
'                   Windows only - msoFileDialogFolderPicker has no macOS counterpart
'----------------------------------------------------------
Private Function PickLibraryFolder() As String
    On Error GoTo ErrH:
Dim oDialog     As FileDialog
Dim oLibrary    As mxMapsLibrary
    Set oDialog = Application.FileDialog(msoFileDialogFolderPicker)
    Set oLibrary = ThisWorkbook.Maps.MapsLibraries.LibraryByRole(peOBJ_MXTPES_LIBROLE_USER, False)
    If Not oLibrary Is Nothing Then oDialog.InitialFileName = oLibrary.Folder
    oDialog.AllowMultiSelect = False
    oDialog.Title = GetText("RBN_CSTRIBBN_MSG_TITL_LIBFOLDERPICK")
    If oDialog.Show = -1 Then PickLibraryFolder = oDialog.SelectedItems(1)
    Exit Function
ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mmodCustomRibbon.PickLibraryFolder", Err.Description, Erl
End Function

'--------------
' Button : btHandleMapSources
'--------------
'Callback for btHandleMapSources onAction
Private Sub RCbHandleMapSources(control As IRibbonControl)
    On Error GoTo ErrH:
'---- Bootstraping
    '-- Resets application events manager
    Set ThisWorkbook.AppEvtMngr = Nothing
    Set ThisWorkbook.AppEvtMngr = New mxAppEventsManager
'---- The objects form, then the step it chose
    If Not ActiveWorkbook Is Nothing Then
        ThisWorkbook.Maps.ProcessMapSources
    Else
        MsgBox GetText("RBN_CSTRIBBN_MSG_TEXT_AWKBOOKISREQUIRED"), vbExclamation
    End If
Exit Sub
ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mmodCustomRibbon.RCbHandleMapSources", Err.Description, Erl
End Sub
'Callback for btHandleMapSources getLabel
Private Sub RCbHandleMapSourcesGetLabel(control As IRibbonControl, ByRef returnedVal)
    returnedVal = GetText("RBN_CSTRIBBN_CTL_LBEL_HANDLEMAPSOURCES")
End Sub
'Callback for btHandleMapSources getVisible
Private Sub RCbHandleMapSourcesGetVisible(control As IRibbonControl, ByRef returnedVal)
    On Error GoTo ErrH:
    If Not ActiveSheet Is Nothing Then
        returnedVal = _
          Not ThisWorkbook.Maps.MapsSheets.IsAMapSourceSheet(ActiveSheet.CodeName) _
          And Not ThisWorkbook.Maps.MapsSheets.IsAGroupsListSheet(ActiveSheet.CodeName) _
          And Not ThisWorkbook.Maps.MapsSheets.IsAMapTranslationSheet(ActiveSheet.CodeName) _
          And Not ThisWorkbook.Maps.MapsSheets.IsAGroupsTranslationSheet(ActiveSheet.CodeName) _
          And Not ThisWorkbook.Maps.MapsSheets.IsAGroupsMatrixSheet(ActiveSheet.CodeName)
    Else
        returnedVal = True
    End If
    Exit Sub
ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mmodCustomRibbon.RCbHandleMapSourcesGetVisible", Err.Description, Erl
End Sub
'Callback for btHandleMapSources getScreentip
Private Sub RCbHandleMapSourcesGetScreentip(control As IRibbonControl, ByRef returnedVal)
    returnedVal = GetText("RBN_CSTRIBBN_CTL_SCTP_HANDLEMAPSOURCES")
End Sub
'Callback for btHandleMapSources getSupertip
Private Sub RCbHandleMapSourcesGetSupertip(control As IRibbonControl, ByRef returnedVal)
    returnedVal = GetText("RBN_CSTRIBBN_CTL_SPTP_HANDLEMAPSOURCES")
End Sub

'--------------
' Button : btHandleGroupsLists
'--------------
'Callback for btHandleGroupsLists onAction
Private Sub RCbHandleGroupsLists(control As IRibbonControl)
    On Error GoTo ErrH:
'---- Bootstraping
    '-- Resets application events manager
    Set ThisWorkbook.AppEvtMngr = Nothing
    Set ThisWorkbook.AppEvtMngr = New mxAppEventsManager
'---- The objects form, then the step it chose
    If Not ActiveWorkbook Is Nothing Then
        ThisWorkbook.Maps.MapsGroupsListSheet.ProcessGroupsLists
    Else
        MsgBox GetText("RBN_CSTRIBBN_MSG_TEXT_AWKBOOKISREQUIRED"), vbExclamation
    End If
Exit Sub
ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mmodCustomRibbon.RCbHandleGroupsLists", Err.Description, Erl
End Sub
'Callback for btHandleGroupsLists getLabel
Private Sub RCbHandleGroupsListsGetLabel(control As IRibbonControl, ByRef returnedVal)
    returnedVal = GetText("RBN_CSTRIBBN_CTL_LBEL_HANDLEGROUPSLISTS")
End Sub
'Callback for btHandleGroupsLists getVisible
Private Sub RCbHandleGroupsListsGetVisible(control As IRibbonControl, ByRef returnedVal)
    On Error GoTo ErrH:
    '-- mirrors its twin : hidden on the object being authored - a matrix, or a list's working copy -,
    '   where grNewGroupsList already carries the steps of that authoring
    If Not ActiveSheet Is Nothing Then
        returnedVal = Not ThisWorkbook.Maps.MapsSheets.IsAGroupsMatrixSheet(ActiveSheet.CodeName) _
                      And Not IsGroupsListCopyActive() And Not IsLibrarySheetActive()
    Else
        returnedVal = True
    End If
    Exit Sub
ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mmodCustomRibbon.RCbHandleGroupsListsGetVisible", Err.Description, Erl
End Sub

'Callback for btHandleGroupsLists getScreentip
Private Sub RCbHandleGroupsListsGetScreentip(control As IRibbonControl, ByRef returnedVal)
    returnedVal = GetText("RBN_CSTRIBBN_CTL_SCTP_HANDLEGROUPSLISTS")
End Sub
'Callback for btHandleGroupsLists getSupertip
Private Sub RCbHandleGroupsListsGetSupertip(control As IRibbonControl, ByRef returnedVal)
    returnedVal = GetText("RBN_CSTRIBBN_CTL_SPTP_HANDLEGROUPSLISTS")
End Sub

'--------------
' Button : btHideLibrary
'--------------
'Callback for btHideLibrary onAction
Private Sub RCbHideLibrary(control As IRibbonControl)
    On Error GoTo ErrH:
Dim oLibrary As mxMapsLibrary
    Set oLibrary = ActiveSheetLibrary()
    If oLibrary Is Nothing Then _
        Err.Raise peERR_ERRHDL_CODENBR_SHEETWRONGLIBRARY, "mmodCustomRibbon.RCbHideLibrary", _
            "The active sheet is not in a library : the ribbon was not refreshed when it changed."
    ThisWorkbook.Maps.MapsLibraries.HideLibraryAfterEditing oLibrary
    Exit Sub
ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mmodCustomRibbon.RCbHideLibrary", Err.Description, Erl
End Sub
'Callback for btHideLibrary getLabel
Private Sub RCbHideLibraryGetLabel(control As IRibbonControl, ByRef returnedVal)
    returnedVal = GetText("RBN_CSTRIBBN_CTL_LBEL_HIDELIBRARY")
End Sub
'Callback for btHideLibrary getVisible
Private Sub RCbHideLibraryGetVisible(control As IRibbonControl, ByRef returnedVal)
    On Error GoTo ErrH:
    returnedVal = IsLibrarySheetActive()
    Exit Sub
ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mmodCustomRibbon.RCbHideLibraryGetVisible", Err.Description, Erl
End Sub
'Callback for btHideLibrary getScreentip
Private Sub RCbHideLibraryGetScreentip(control As IRibbonControl, ByRef returnedVal)
    returnedVal = GetText("RBN_CSTRIBBN_CTL_SCTP_HIDELIBRARY")
End Sub
'Callback for btHideLibrary getSupertip
Private Sub RCbHideLibraryGetSupertip(control As IRibbonControl, ByRef returnedVal)
    returnedVal = GetText("RBN_CSTRIBBN_CTL_SPTP_HIDELIBRARY")
End Sub

'--------------
' Button : btSaveLibrary
'--------------
'Callback for btSaveLibrary onAction
Private Sub RCbSaveLibrary(control As IRibbonControl)
    On Error GoTo ErrH:
Dim oLibrary As mxMapsLibrary
    Set oLibrary = ActiveSheetLibrary()
    If oLibrary Is Nothing Then _
        Err.Raise peERR_ERRHDL_CODENBR_SHEETWRONGLIBRARY, "mmodCustomRibbon.RCbSaveLibrary", _
            "The active sheet is not in a library : the ribbon was not refreshed when it changed."
    oLibrary.SaveLibrary            'raises on a read-only library : the button is hidden there
    Exit Sub
ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mmodCustomRibbon.RCbSaveLibrary", Err.Description, Erl
End Sub
'Callback for btSaveLibrary getVisible
'-- N.B : shown only where a save can succeed : the user libraries, and every library in the dev build
'         (OpensReadOnly is False there)
Private Sub RCbSaveLibraryGetVisible(control As IRibbonControl, ByRef returnedVal)
    On Error GoTo ErrH:
Dim oLibrary As mxMapsLibrary
    returnedVal = False
    Set oLibrary = ActiveSheetLibrary()
    If oLibrary Is Nothing Then Exit Sub
    returnedVal = oLibrary.IsWritable
    Exit Sub
ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mmodCustomRibbon.RCbSaveLibraryGetVisible", Err.Description, Erl
End Sub
'Callback for btSaveLibrary getLabel
Private Sub RCbSaveLibraryGetLabel(control As IRibbonControl, ByRef returnedVal)
    returnedVal = GetText("RBN_CSTRIBBN_CTL_LBEL_SAVELIBRARY")
End Sub
'Callback for btSaveLibrary getScreentip
Private Sub RCbSaveLibraryGetScreentip(control As IRibbonControl, ByRef returnedVal)
    returnedVal = GetText("RBN_CSTRIBBN_CTL_SCTP_SAVELIBRARY")
End Sub
'Callback for btSaveLibrary getSupertip
Private Sub RCbSaveLibraryGetSupertip(control As IRibbonControl, ByRef returnedVal)
    returnedVal = GetText("RBN_CSTRIBBN_CTL_SPTP_SAVELIBRARY")
End Sub

'----------------------------------------------------------
'-- Purpose       : The library the active sheet lives in
'-- Prerequisites : none
'-- Invoked       : Me>IsLibrarySheetActive, >RCbLibraryGetLabel, >RCbHideLibrary, >RCbSaveLibrary,
'                   >RCbSaveLibraryGetVisible
'-- Args          : none
'-- Returns       : the library ; Nothing when the active sheet is not in a library, is not a worksheet,
'                   or when the model is not up yet
'-- N.B           : safe from a ribbon refresh : mxMapsLibraries>LibraryOfSheet tests IsOpen before
'                   resolving a workbook, so it never opens a library to answer
'----------------------------------------------------------
Private Function ActiveSheetLibrary() As mxMapsLibrary
    On Error GoTo ErrH:
    If ThisWorkbook.Maps Is Nothing Then Exit Function
    If ActiveSheet Is Nothing Then Exit Function
    If Not TypeOf ActiveSheet Is Worksheet Then Exit Function
    Set ActiveSheetLibrary = ThisWorkbook.Maps.MapsLibraries.LibraryOfSheet(ActiveSheet)
    Exit Function
ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mmodCustomRibbon.ActiveSheetLibrary", Err.Description, Erl
End Function

'----------------------------------------------------------
'-- Purpose       : True while the active sheet lives in a library
'-- Prerequisites : none
'-- Invoked       : Me>RCbHandleGroupsListsGetVisible, >RCbHandleMapSourcesGetVisible, >RCbHideLibraryGetVisible,
'                   >RCbNewGroupsListGetVisible, >RCbNewMapGetVisible, >RCbNewMapSourceGetVisible
'-- Args          : none
'-- Returns       : True on a library sheet
'-- N.B           : the groups whose commands work on ActiveWorkbook hide on a library sheet : they would
'                   target the library
'----------------------------------------------------------
Private Function IsLibrarySheetActive() As Boolean
    On Error GoTo ErrH:
    IsLibrarySheetActive = Not ActiveSheetLibrary() Is Nothing
    Exit Function
ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mmodCustomRibbon.IsLibrarySheetActive", Err.Description, Erl
End Function


'--------------------------
' Group : grMxAbout
'--------------------------

'--------------
' Group : grMxAbout
'--------------
'Callback for grMxAbout getLabel
Private Sub RCbMxAboutGetLabel(control As IRibbonControl, ByRef returnedVal)
    returnedVal = GetText("RBN_CSTRIBBN_CTL_LBEL_GRMXABOUT")
End Sub

'--------------
' Button : btUserDocumentation
'--------------
'Callback for btUserDocumentation onAction
Private Sub RCbShowUserDocumentation(control As IRibbonControl)
    On Error GoTo ErrH:
    ufUserDocumentation.Show
    Exit Sub
ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mmodCustomRibbon.RCbShowUserDocumentation", Err.Description, Erl
End Sub
'Callback for btUserDocumentation getLabel
Private Sub RCbShowUserDocumentationGetLabel(control As IRibbonControl, ByRef returnedVal)
    returnedVal = GetText("RBN_CSTRIBBN_CTL_LBEL_USERDOCUMENTATION")
End Sub
'Callback for btUserDocumentation getScreentip
Private Sub RCbShowUserDocumentationGetScreentip(control As IRibbonControl, ByRef returnedVal)
    returnedVal = GetText("RBN_CSTRIBBN_CTL_SCTP_USERDOCUMENTATION")
End Sub
'Callback for btUserDocumentation getSupertip
Private Sub RCbShowUserDocumentationGetSupertip(control As IRibbonControl, ByRef returnedVal)
    returnedVal = GetText("RBN_CSTRIBBN_CTL_SPTP_USERDOCUMENTATION")
End Sub

'--------------
' Button : btLicence
'--------------
'Callback for btLicence onAction
Private Sub RCbShowLicence(control As IRibbonControl)
    On Error GoTo ErrH:
    ufLicence.Show
    Exit Sub
ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mmodCustomRibbon.RCbShowLicence", Err.Description, Erl
End Sub
'Callback for btLicence getLabel
Private Sub RCbShowLicenceGetLabel(control As IRibbonControl, ByRef returnedVal)
    returnedVal = GetText("RBN_CSTRIBBN_CTL_LBEL_LICENCE")
End Sub
'Callback for btLicence getScreentip
Private Sub RCbShowLicenceGetScreentip(control As IRibbonControl, ByRef returnedVal)
    returnedVal = GetText("RBN_CSTRIBBN_CTL_SCTP_LICENCE")
End Sub
'Callback for btLicence getSupertip
Private Sub RCbShowLicenceGetSupertip(control As IRibbonControl, ByRef returnedVal)
    returnedVal = GetText("RBN_CSTRIBBN_CTL_SPTP_LICENCE")
End Sub

'--------------
' Button : btCheckInstallation
'--------------
'Callback for btCheckInstallation onAction
Private Sub RCbCheckInstallation(control As IRibbonControl)
    On Error GoTo ErrH:
    ThisWorkbook.Maps.MapsInstallation.VerifyInstallation
    Exit Sub
ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mmodCustomRibbon.RCbCheckInstallation", Err.Description, Erl
End Sub
'Callback for btCheckInstallation getLabel
Private Sub RCbCheckInstallationGetLabel(control As IRibbonControl, ByRef returnedVal)
    returnedVal = GetText("RBN_CSTRIBBN_CTL_LBEL_CHECKINSTALL")
End Sub
'Callback for btCheckInstallation getScreentip
Private Sub RCbCheckInstallationGetScreentip(control As IRibbonControl, ByRef returnedVal)
    returnedVal = GetText("RBN_CSTRIBBN_CTL_SCTP_CHECKINSTALL")
End Sub
'Callback for btCheckInstallation getSupertip
Private Sub RCbCheckInstallationGetSupertip(control As IRibbonControl, ByRef returnedVal)
    returnedVal = GetText("RBN_CSTRIBBN_CTL_SPTP_CHECKINSTALL")
End Sub


'--------------------------
' Group : grNewMapSource
'--------------------------
' N.B. : this group is only visible when a new map source is being processed

'--------------
' Group : grNewMapSource
'--------------
'Callback for grNewMapSource getVisible
Private Sub RCbNewMapSourceGetVisible(control As IRibbonControl, ByRef returnedVal)
    returnedVal = False
    If ThisWorkbook.Maps Is Nothing Then Exit Sub
    If ActiveSheet Is Nothing Then Exit Sub
    If IsLibrarySheetActive() Then Exit Sub
    With ThisWorkbook.Maps
        returnedVal = .MapsSheets.IsAProcessedMapSourceSheet(ActiveSheet) _
          Or .MapsSheets.IsAMapSourceSheet(ActiveSheet.CodeName) _
          Or .MapsTranslationAuthoring.IsDraftSheet(ActiveSheet)
    End With
End Sub
'Callback for grNewMapSource getLabel
Private Sub RCbNewMapSourceGetLabel(control As IRibbonControl, ByRef returnedVal)
    returnedVal = GetText("RBN_CSTRIBBN_CTL_LBEL_GRNEWMAPSOURCE")
End Sub

'--------------
' Button : btShowMapSourceExample
'--------------
'Callback for btShowMapSourceExample onAction
Private Sub RCbShowMapSourceExample(control As IRibbonControl)
    On Error GoTo ErrH:
    Dim mxMpSrcSht As New mxMapSourceSheet
    mxMpSrcSht.ShowMapSourceExample
    Set mxMpSrcSht = Nothing
    Exit Sub
ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mmodCustomRibbon.RCbShowMapSourceExample", Err.Description, Erl
End Sub
'Callback for btShowMapSourceExample getLabel
Private Sub RCbShowMapSourceExampleGetLabel(control As IRibbonControl, ByRef returnedVal)
    returnedVal = GetText("RBN_CSTRIBBN_CTL_LBEL_SHOWMAPSOURCEEXAMPLE")
End Sub
'Callback for btShowMapSourceExample getEnabled
Private Sub RCbShowMapSourceExampleGetEnabled(control As IRibbonControl, ByRef returnedVal)
    GetEnabled control, returnedVal '-- the shared rule first (GetEnabled : a formatting form up greys every tagged control)
    If returnedVal And Not ThisWorkbook.Maps Is Nothing Then _
        returnedVal = (Len(ThisWorkbook.Maps.MapsTranslationAuthoring.PendingTranslationMatrixName) = 0)
End Sub
'Callback for btShowMapSourceExample getScreentip
Private Sub RCbShowMapSourceExampleGetScreentip(control As IRibbonControl, ByRef returnedVal)
    returnedVal = GetText("RBN_CSTRIBBN_CTL_SCTP_SHOWMAPSOURCEEXAMPLE")
End Sub
'Callback for btShowMapSourceExample getSupertip
Private Sub RCbShowMapSourceExampleGetSupertip(control As IRibbonControl, ByRef returnedVal)
    returnedVal = GetText("RBN_CSTRIBBN_CTL_SPTP_SHOWMAPSOURCEEXAMPLE")
End Sub

'--------------
' Button : btImportSvgToSource
'--------------
'Callback for btImportSvgToSource onAction
Private Sub RCbImportSvgToSource(control As IRibbonControl)
    On Error GoTo ErrH:
    With ThisWorkbook.Maps.SourceSheetForNewMap
        .IsSourceInVisibleWorkbook = True
        .AuthoringSourceCodeName = ActiveSheet.CodeName
        ThisWorkbook.Maps.MapsSvgImport.ImportSvgInteractive ThisWorkbook.Maps.SourceSheetForNewMap
        .IsSourceInVisibleWorkbook = False 'restores the scratch to its default state (imported mode)
    End With
    InvalidateRibbon
    Exit Sub
ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mmodCustomRibbon.RCbImportSvgToSource", Err.Description, Erl
End Sub
'Callback for btImportSvgToSource getEnabled
Private Sub RCbImportSvgToSourceGetEnabled(control As IRibbonControl, ByRef returnedVal)
    On Error GoTo ErrH:
    returnedVal = False
    If msControlsEnabledTag = "0" Then Exit Sub
    If ThisWorkbook.Maps Is Nothing Then Exit Sub
    If Not ActiveSheet Is Nothing Then _
      returnedVal = ThisWorkbook.Maps.MapsSheets.IsAProcessedMapSourceSheet(ActiveSheet)
    Exit Sub
ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mmodCustomRibbon.RCbImportSvgToSourceGetEnabled", Err.Description, Erl
End Sub
'Callback for btImportSvgToSource getLabel
Private Sub RCbImportSvgToSourceGetLabel(control As IRibbonControl, ByRef returnedVal)
    returnedVal = GetText("RBN_CSTRIBBN_CTL_LBEL_IMPORTSVG")
End Sub
'Callback for btImportSvgToSource getScreenTip
Private Sub RCbImportSvgToSourceGetScreentip(control As IRibbonControl, ByRef returnedVal)
    returnedVal = GetText("RBN_CSTRIBBN_CTL_SCTP_IMPORTSVG")
End Sub

'--------------
' Button : btControlMapSource
'--------------
'Callback for btControlMapSource onAction
Private Sub RCbControlMapSource(control As IRibbonControl)
    On Error GoTo ErrH:
    Set ThisWorkbook.Maps.TestingMap = New mxMap
    ThisWorkbook.Maps.TestingMap.MapSourceSheet.ControlNewMapSourceSheet
    InvalidateRibbon
    Exit Sub
ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mmodCustomRibbon.RCbControlMapSource", Err.Description, Erl
End Sub
'Callback for btControlMapSource getLabel
Private Sub RCbControlMapSourceGetLabel(control As IRibbonControl, ByRef returnedVal)
    returnedVal = GetText("RBN_CSTRIBBN_CTL_LBEL_CONTROLMAPSOURCE")
End Sub
'Callback for btControlMapSource getScreentip
Private Sub RCbControlMapSourceGetScreentip(control As IRibbonControl, ByRef returnedVal)
    returnedVal = GetText("RBN_CSTRIBBN_CTL_SCTP_CONTROLMAPSOURCE")
End Sub
'Callback for btControlMapSource getSupertip
Private Sub RCbControlMapSourceGetSupertip(control As IRibbonControl, ByRef returnedVal)
    returnedVal = GetText("RBN_CSTRIBBN_CTL_SPTP_CONTROLMAPSOURCE")
End Sub
'Callback for btControlMapSource getEnabled
Private Sub RCbControlMapSourceGetEnabled(control As IRibbonControl, ByRef returnedVal)
    returnedVal = False
    If ThisWorkbook.Maps Is Nothing Or ActiveSheet Is Nothing Then Exit Sub
    If msControlsEnabledTag = "0" Then Exit Sub
    returnedVal = ThisWorkbook.Maps.MapsSheets.IsAProcessedMapSourceSheet(ActiveSheet) _
                  And Len(ThisWorkbook.Maps.MapsTranslationAuthoring.PendingTranslationMatrixName) = 0
End Sub

'--------------
' Button : btTestMapDrawing
'--------------
'Callback for btTestMapDrawing onAction
Private Sub RCbTestMapDrawing(control As IRibbonControl)
    On Error GoTo ErrH:
    If ThisWorkbook.Maps.TestingMap Is Nothing Then
        MsgBox GetText("PJT_EDTMXSHT_MSG_TEXT_NEWMAPMAPDRAWINFFAILED"), vbExclamation
    Else
        ThisWorkbook.Maps.TestingMap.MapSourceSheet.TestMapDrawing
    End If
    InvalidateRibbon
    Exit Sub
ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mmodCustomRibbon.RCbTestMapDrawing", Err.Description, Erl
End Sub
'Callback for btTestMapDrawing getLabel
Private Sub RCbTestMapDrawingGetLabel(control As IRibbonControl, ByRef returnedVal)
    returnedVal = GetText("RBN_CSTRIBBN_CTL_LBEL_TESTMAPDRAWING")
End Sub
'Callback for btTestMapDrawing getScreentip
Private Sub RCbTestMapDrawingGetScreentip(control As IRibbonControl, ByRef returnedVal)
    returnedVal = GetText("RBN_CSTRIBBN_CTL_SCTP_TESTMAPDRAWING")
End Sub
'Callback for btTestMapDrawing getSupertip
Private Sub RCbTestMapDrawingGetSupertip(control As IRibbonControl, ByRef returnedVal)
    returnedVal = GetText("RBN_CSTRIBBN_CTL_SPTP_TESTMAPDRAWING")
End Sub
'Callback for btTestMapDrawing getEnabled
Private Sub RCbTestMapDrawingGetEnabled(control As IRibbonControl, ByRef returnedVal)
    returnedVal = False
    If ThisWorkbook.Maps Is Nothing Then Exit Sub
    If ThisWorkbook.Maps.TestingMap Is Nothing Then Exit Sub
    If msControlsEnabledTag = "0" Then Exit Sub
    returnedVal = ThisWorkbook.Maps.TestingMap.MapSourceSheet.DataTableChecked _
                  And Len(ThisWorkbook.Maps.MapsTranslationAuthoring.PendingTranslationMatrixName) = 0
End Sub

'--------------
' Button : btFinalizeMapSource
'--------------
'Callback for btFinalizeMapSource onAction
Private Sub RCbFinalizeMapSource(control As IRibbonControl)
    On Error GoTo ErrH:
    With ThisWorkbook
'---- Exits if add-on is not initialized
    If .Maps Is Nothing Then
        MsgBox GetText("ERR_CSTRIBBN_MSG_TEXT_ADDINLOADINGERROR"), _
               vbExclamation, GetText("ERR_CSTRIBBN_MSG_TITL_ADDINLOADINGERROR")
        Exit Sub
    End If
    With .Maps
        If .TestingMap Is Nothing Then
            MsgBox GetText("PJT_EDTMXSHT_MSG_TEXT_NEWMAPMAPDRAWINFFAILED"), vbExclamation
        Else
            .TestingMap.MapSourceSheet.FinalizeMapSource peOBJ_MXTPES_LIBROLE_USER
        End If
    End With
    End With
    InvalidateRibbon
    Exit Sub
ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mmodCustomRibbon.RCbFinalizeMapSource", Err.Description, Erl
End Sub
'Callback for btFinalizeMapSource getLabel
Private Sub RCbFinalizeMapSourceGetLabel(control As IRibbonControl, ByRef returnedVal)
    returnedVal = GetText("RBN_CSTRIBBN_CTL_LBEL_FINALIZEMAPSOURCE")
End Sub
'Callback for btFinalizeMapSource getScreentip
Private Sub RCbFinalizeMapSourceGetScreentip(control As IRibbonControl, ByRef returnedVal)
    returnedVal = GetText("RBN_CSTRIBBN_CTL_SCTP_FINALIZEMAPSOURCE")
End Sub
'Callback for btFinalizeMapSource getSupertip
Private Sub RCbFinalizeMapSourceGetSupertip(control As IRibbonControl, ByRef returnedVal)
    returnedVal = GetText("RBN_CSTRIBBN_CTL_SPTP_FINALIZEMAPSOURCE")
End Sub
'Callback for btFinalizeMapSource getEnabled
Private Sub RCbFinalizeMapSourceGetEnabled(control As IRibbonControl, ByRef returnedVal)
    returnedVal = False
    If ThisWorkbook.Maps Is Nothing Then Exit Sub
    If ThisWorkbook.Maps.TestingMap Is Nothing Then Exit Sub
    If msControlsEnabledTag = "0" Then Exit Sub
    returnedVal = ThisWorkbook.Maps.TestingMap.MapSourceSheet.MapDrawingChecked _
                  And Len(ThisWorkbook.Maps.MapsTranslationAuthoring.PendingTranslationMatrixName) = 0
End Sub

'--------------
' Button : btFinalizeMapSourceToProductLib   (dev build only)
'--------------
'Callback for btFinalizeMapSourceToProductLib onAction
Private Sub RCbFinalizeMapSourceToProductLib(control As IRibbonControl)
    On Error GoTo ErrH:
    With ThisWorkbook
    If .Maps Is Nothing Then
        MsgBox GetText("ERR_CSTRIBBN_MSG_TEXT_ADDINLOADINGERROR"), _
               vbExclamation, GetText("ERR_CSTRIBBN_MSG_TITL_ADDINLOADINGERROR")
        Exit Sub
    End If
    With .Maps
        If .TestingMap Is Nothing Then
            MsgBox GetText("PJT_EDTMXSHT_MSG_TEXT_NEWMAPMAPDRAWINFFAILED"), vbExclamation
        Else
            .TestingMap.MapSourceSheet.FinalizeMapSource peOBJ_MXTPES_LIBROLE_PRODUCT
        End If
    End With
    End With
    InvalidateRibbon
    Exit Sub
ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mmodCustomRibbon.RCbFinalizeMapSourceToProductLib", Err.Description, Erl
End Sub
'Callback for btFinalizeMapSourceToProductLib getVisible
Private Sub RCbFinalizeMapSourceToProductLibGetVisible(control As IRibbonControl, ByRef returnedVal)
    returnedVal = False
    If ThisWorkbook.Maps Is Nothing Then Exit Sub
    returnedVal = ThisWorkbook.IsDevBuild
End Sub
'Callback for btFinalizeMapSourceToProductLib getEnabled
Private Sub RCbFinalizeMapSourceToProductLibGetEnabled(control As IRibbonControl, ByRef returnedVal)
    RCbFinalizeMapSourceGetEnabled control, returnedVal
End Sub
'Callback for btFinalizeMapSourceToProductLib getLabel
Private Sub RCbFinalizeMapSourceToProductLibGetLabel(control As IRibbonControl, ByRef returnedVal)
    returnedVal = GetText("RBN_CSTRIBBN_CTL_LBEL_FINALIZEMAPSOURCETOPRODUCTLIB")
End Sub
'Callback for btFinalizeMapSourceToProductLib getScreentip
Private Sub RCbFinalizeMapSourceToProductLibGetScreentip(control As IRibbonControl, ByRef returnedVal)
    returnedVal = GetText("RBN_CSTRIBBN_CTL_SCTP_FINALIZEMAPSOURCETOPRODUCTLIB")
End Sub
'Callback for btFinalizeMapSourceToProductLib getSupertip
Private Sub RCbFinalizeMapSourceToProductLibGetSupertip(control As IRibbonControl, ByRef returnedVal)
    returnedVal = GetText("RBN_CSTRIBBN_CTL_SPTP_FINALIZEMAPSOURCETOPRODUCTLIB")
End Sub

'--------------
' Button : btDiscardTranslationMatrix
'--------------
'Callback for btDiscardTranslationMatrix onAction
Private Sub RCbDiscardTranslationMatrix(control As IRibbonControl)
    On Error GoTo ErrH:
    ThisWorkbook.Maps.MapsTranslationAuthoring.DiscardTranslationMatrix
    InvalidateRibbon
    Exit Sub
ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mmodCustomRibbon.RCbDiscardTranslationMatrix", Err.Description, Erl
End Sub
'Callback for btDiscardTranslationMatrix getEnabled
Private Sub RCbDiscardTranslationMatrixGetEnabled(control As IRibbonControl, ByRef returnedVal)
    If Not ThisWorkbook.Maps Is Nothing Then
    returnedVal = (Len(ThisWorkbook.Maps.MapsTranslationAuthoring.PendingTranslationMatrixName) > 0)
    End If
End Sub
'Callback for btDiscardTranslationMatrix getLabel
Private Sub RCbDiscardTranslationMatrixGetLabel(control As IRibbonControl, ByRef returnedVal)
    returnedVal = GetText("RBN_CSTRIBBN_CTL_LBEL_DISCARDTRANSMATRIX")
End Sub
'Callback for btDiscardTranslationMatrix getScreenTip
Private Sub RCbDiscardTranslationMatrixGetScreentip(control As IRibbonControl, ByRef returnedVal)
    returnedVal = GetText("RBN_CSTRIBBN_CTL_SCTP_DISCARDTRANSMATRIX")
End Sub
'Callback for btDiscardTranslationMatrix getSuperTip
Private Sub RCbDiscardTranslationMatrixGetSupertip(control As IRibbonControl, ByRef returnedVal)
    returnedVal = GetText("RBN_CSTRIBBN_CTL_SPTP_DISCARDTRANSMATRIX")
End Sub

'--------------
' Button : btAddTranslationMatrix
'--------------
'Callback for btAddTranslationMatrix onAction
Private Sub RCbAddTranslationMatrix(control As IRibbonControl)
    On Error GoTo ErrH:
    Dim sMatrixName As String
    With ThisWorkbook.Maps.MapsTranslationAuthoring
    sMatrixName = .PendingTranslationMatrixName
    If Len(sMatrixName) = 0 Then Exit Sub
    If .ControlTranslationMatrix(sMatrixName) Then
        .ImportTranslationMatrixToAddIn sMatrixName
        InvalidateRibbon
    End If
    End With
    Exit Sub
ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mmodCustomRibbon.RCbAddTranslationMatrix", Err.Description, Erl
End Sub
'Callback for btAddTranslationMatrix getEnabled
Private Sub RCbAddTranslationMatrixGetEnabled(control As IRibbonControl, ByRef returnedVal)
    returnedVal = False
    If Not ThisWorkbook.Maps Is Nothing Then
    returnedVal = (Len(ThisWorkbook.Maps.MapsTranslationAuthoring.PendingTranslationMatrixName) > 0) 'only enabled when a 'MapTxxxx' sheet is being edited
    End If
End Sub
'Callback for btAddTranslationMatrix getLabel
Private Sub RCbAddTranslationMatrixGetLabel(control As IRibbonControl, ByRef returnedVal)
    returnedVal = GetText("RBN_CSTRIBBN_CTL_LBEL_ADDTRANSMATRIX")
End Sub
'Callback for btAddTranslationMatrix getScreentip
Private Sub RCbAddTranslationMatrixGetScreentip(control As IRibbonControl, ByRef returnedVal)
    returnedVal = GetText("RBN_CSTRIBBN_CTL_SCTP_ADDTRANSMATRIX")
End Sub
'Callback for btAddTranslationMatrix getSupertip
Private Sub RCbAddTranslationMatrixGetSupertip(control As IRibbonControl, ByRef returnedVal)
    returnedVal = GetText("RBN_CSTRIBBN_CTL_SPTP_ADDTRANSMATRIX")
End Sub


'--------------------------
' Group : grNewGroupsList
'--------------------------
'N.B. : this group is only visible while a groups list is being authored

'--------------
' Group : grNewGroupsList
'--------------
'Callback for grNewGroupsList getVisible
'-- N.B : the group belongs to the matrix being authored, or to the working copy of a list being
'         modified (workflow 5.3) - never to a list in its library
Private Sub RCbNewGroupsListGetVisible(control As IRibbonControl, ByRef returnedVal)
    On Error GoTo ErrH:
    returnedVal = False
    If ThisWorkbook.Maps Is Nothing Then Exit Sub
    If ActiveSheet Is Nothing Then Exit Sub
    If IsLibrarySheetActive() Then Exit Sub
    returnedVal = ThisWorkbook.Maps.MapsSheets.IsAGroupsMatrixSheet(ActiveSheet.CodeName) Or IsGroupsListCopyActive()
    Exit Sub
ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mmodCustomRibbon.RCbNewGroupsListGetVisible", Err.Description, Erl
End Sub
'Callback for grNewGroupsList getLabel
Private Sub RCbNewGroupsListGetLabel(control As IRibbonControl, ByRef returnedVal)
    returnedVal = GetText("RBN_CSTRIBBN_CTL_LBEL_GRNEWGROUPSLIST")
End Sub
'Callback for btAddGroupsListToLibrary, btControlGroupsList, btAddGroupsTranslationMatrix getEnabled
Private Sub RCbGroupsListStepGetEnabled(control As IRibbonControl, ByRef returnedVal)
    returnedVal = (msControlsEnabledTag <> "0")
End Sub

'--------------
' Button : btPickGroupsTaxonomyNode
'--------------
'----------------------------------------------------------
'-- Purpose       : Ribbon onAction : files the selected groups of a groups matrix, or of a groups list
'                   working copy, under a taxonomy node picked in a tree
'                   (mxMapsGroupsListSheet>PickGroupsTaxonomyNode)
'-- Prerequisites : none
'-- Invoked       : ribbon btPickGroupsTaxonomyNode onAction
'-- Args          : control - the ribbon control
'-- N.B           : an aid, not a step : enabled like the steps (RCbGroupsListStepGetEnabled)
'----------------------------------------------------------
Private Sub RCbPickGroupsTaxonomyNode(control As IRibbonControl)
    On Error GoTo ErrH:
    ThisWorkbook.Maps.MapsGroupsListSheet.PickGroupsTaxonomyNode
    Exit Sub
ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mmodCustomRibbon.RCbPickGroupsTaxonomyNode", Err.Description, Erl
End Sub
'Callback for btPickGroupsTaxonomyNode getLabel
Private Sub RCbPickGroupsTaxonomyNodeGetLabel(control As IRibbonControl, ByRef returnedVal)
    returnedVal = GetText("RBN_CSTRIBBN_CTL_LBEL_PICKGROUPSTAXONOMYNODE")
End Sub
'Callback for btPickGroupsTaxonomyNode getScreentip
Private Sub RCbPickGroupsTaxonomyNodeGetScreentip(control As IRibbonControl, ByRef returnedVal)
    returnedVal = GetText("RBN_CSTRIBBN_CTL_SCTP_PICKGROUPSTAXONOMYNODE")
End Sub
'Callback for btPickGroupsTaxonomyNode getSupertip
Private Sub RCbPickGroupsTaxonomyNodeGetSupertip(control As IRibbonControl, ByRef returnedVal)
    returnedVal = GetText("RBN_CSTRIBBN_CTL_SPTP_PICKGROUPSTAXONOMYNODE")
End Sub

'--------------
' Button : btAddGroupsListToLibrary
'--------------
'Callback for btAddGroupsListToLibrary onAction
'-- N.B : a matrix is turned into a new list ; a list's working copy is saved over its original, or as a
'         new list (workflow 5.3)
Private Sub RCbAddGroupsListToLibrary(control As IRibbonControl)
    On Error GoTo ErrH:
    If IsGroupsListCopyActive() Then
        ThisWorkbook.Maps.MapsGroupsListSheet.SaveGroupsListCopy
    Else
        ThisWorkbook.Maps.MapsGroupsListSheet.GenerateGroupsListFromMatrix
    End If
    InvalidateRibbon
    Exit Sub
ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mmodCustomRibbon.RCbAddGroupsListToLibrary", Err.Description, Erl
End Sub
'Callback for btAddGroupsListToLibrary getEnabled
Private Sub RCbAddGroupsListToLibraryGetEnabled(control As IRibbonControl, ByRef returnedVal)
    On Error GoTo ErrH:
    returnedVal = False
    If msControlsEnabledTag = "0" Then Exit Sub
    If ThisWorkbook.Maps Is Nothing Then Exit Sub
    If ActiveSheet Is Nothing Then Exit Sub
    returnedVal = ThisWorkbook.Maps.MapsGroupsListSheet.IsCheckedGroupsSheet(ActiveSheet)
    Exit Sub
ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mmodCustomRibbon.RCbAddGroupsListToLibraryGetEnabled", Err.Description, Erl
End Sub
'Callback for btAddGroupsListToLibrary getLabel
Private Sub RCbAddGroupsListToLibraryGetLabel(control As IRibbonControl, ByRef returnedVal)
    On Error GoTo ErrH:
    If IsGroupsListCopyActive() Then
        returnedVal = GetText("RBN_CSTRIBBN_CTL_LBEL_SAVEGROUPSLISTCOPY")
    Else
        returnedVal = GetText("RBN_CSTRIBBN_CTL_LBEL_ADDGROUPSLISTTOLIBRARY")
    End If
    Exit Sub
ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mmodCustomRibbon.RCbAddGroupsListToLibraryGetLabel", Err.Description, Erl
End Sub
'Callback for btAddGroupsListToLibrary getScreentip
Private Sub RCbAddGroupsListToLibraryGetScreentip(control As IRibbonControl, ByRef returnedVal)
    On Error GoTo ErrH:
    If IsGroupsListCopyActive() Then
        returnedVal = GetText("RBN_CSTRIBBN_CTL_SCTP_SAVEGROUPSLISTCOPY")
    Else
        returnedVal = GetText("RBN_CSTRIBBN_CTL_SCTP_ADDGROUPSLISTTOLIBRARY")
    End If
    Exit Sub
ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mmodCustomRibbon.RCbAddGroupsListToLibraryGetScreentip", Err.Description, Erl
End Sub
'Callback for btAddGroupsListToLibrary getSupertip
Private Sub RCbAddGroupsListToLibraryGetSupertip(control As IRibbonControl, ByRef returnedVal)
    On Error GoTo ErrH:
    If IsGroupsListCopyActive() Then
        returnedVal = GetText("RBN_CSTRIBBN_CTL_SPTP_SAVEGROUPSLISTCOPY")
    Else
        returnedVal = GetText("RBN_CSTRIBBN_CTL_SPTP_ADDGROUPSLISTTOLIBRARY")
    End If
    Exit Sub
ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mmodCustomRibbon.RCbAddGroupsListToLibraryGetSupertip", Err.Description, Erl
End Sub

'--------------
' Button : btControlGroupsList
'--------------
'Callback for btControlGroupsList onAction
Private Sub RCbControlGroupsList(control As IRibbonControl)
    On Error GoTo ErrH:
    If IsGroupsListCopyActive() Then
        ThisWorkbook.Maps.MapsGroupsListSheet.ControlGroupsList
    Else
        ThisWorkbook.Maps.MapsGroupsListSheet.ControlGroupsMatrix
    End If
    InvalidateRibbon        'the control decides whether the save step is enabled
    Exit Sub
ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mmodCustomRibbon.RCbControlGroupsList", Err.Description, Erl
End Sub
'Callback for btControlGroupsList getLabel
Private Sub RCbControlGroupsListGetLabel(control As IRibbonControl, ByRef returnedVal)
    On Error GoTo ErrH:
    If IsGroupsListCopyActive() Then
        returnedVal = GetText("RBN_CSTRIBBN_CTL_LBEL_CONTROLGROUPSLISTCOPY")
    Else
        returnedVal = GetText("RBN_CSTRIBBN_CTL_LBEL_CONTROLGROUPSLIST")
    End If
    Exit Sub
ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mmodCustomRibbon.RCbControlGroupsListGetLabel", Err.Description, Erl
End Sub
'Callback for btControlGroupsList getScreentip
Private Sub RCbControlGroupsListGetScreentip(control As IRibbonControl, ByRef returnedVal)
    On Error GoTo ErrH:
    If IsGroupsListCopyActive() Then
        returnedVal = GetText("RBN_CSTRIBBN_CTL_SCTP_CONTROLGROUPSLISTCOPY")
    Else
        returnedVal = GetText("RBN_CSTRIBBN_CTL_SCTP_CONTROLGROUPSLIST")
    End If
    Exit Sub
ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mmodCustomRibbon.RCbControlGroupsListGetScreentip", Err.Description, Erl
End Sub
'Callback for btControlGroupsList getSupertip
Private Sub RCbControlGroupsListGetSupertip(control As IRibbonControl, ByRef returnedVal)
    On Error GoTo ErrH:
    If IsGroupsListCopyActive() Then
        returnedVal = GetText("RBN_CSTRIBBN_CTL_SPTP_CONTROLGROUPSLISTCOPY")
    Else
        returnedVal = GetText("RBN_CSTRIBBN_CTL_SPTP_CONTROLGROUPSLIST")
    End If
    Exit Sub
ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mmodCustomRibbon.RCbControlGroupsListGetSupertip", Err.Description, Erl
End Sub

'----------------------------------------------------------
'-- Purpose       : True while the active sheet is the working copy of a groups list
'-- Prerequisites : none
'-- Invoked       : Me>RCbAddGroupsListToLibrary, >RCbAddGroupsListToLibraryGetLabel,
'                   >RCbAddGroupsListToLibraryGetScreentip, >RCbAddGroupsListToLibraryGetSupertip,
'                   >RCbControlGroupsList, >RCbControlGroupsListGetLabel, >RCbControlGroupsListGetScreentip,
'                   >RCbControlGroupsListGetSupertip, >RCbHandleGroupsListsGetVisible,
'                   >RCbNewGroupsListGetVisible
'-- Args          : none
'-- Returns       : True on a list working copy ; False otherwise, the matrix included
'-- N.B           : the three buttons of grNewGroupsList route on it : the matrix and the list copy share
'                   the group, each step doing its own form's job
'----------------------------------------------------------
Private Function IsGroupsListCopyActive() As Boolean
    On Error GoTo ErrH:
    If ThisWorkbook.Maps Is Nothing Then Exit Function
    If ActiveSheet Is Nothing Then Exit Function
    If Not TypeOf ActiveSheet Is Worksheet Then Exit Function
    IsGroupsListCopyActive = ThisWorkbook.Maps.MapsSheets.IsAGroupsListWorkingCopy(ActiveSheet)
    Exit Function
ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mmodCustomRibbon.IsGroupsListCopyActive", Err.Description, Erl
End Function



' Callbacks for data and datashapes handling command buttons
'--------------------------
' Group : grDShapesHandling
'--------------------------

'--------------
' Group : grDShapesHandling
'--------------
'Callback for grDShapesHandling getVisible
Private Sub RCbDShapesHandlingGetVisible(control As IRibbonControl, ByRef returnedVal)
    returnedVal = False
    If ThisWorkbook.Maps Is Nothing Then Exit Sub
    If ThisWorkbook.Maps.ActiveMap Is Nothing Then Exit Sub
    returnedVal = Not ThisWorkbook.Maps.ActiveMap Is Nothing
End Sub
'Callback for grDShapesHandling getLabel
Private Sub RCbDShapesHandlingGetLabel(control As IRibbonControl, ByRef returnedVal)
    returnedVal = GetText("RBN_CSTRIBBN_CTL_LBEL_GRDSHAPESHANDLING")
End Sub

'Callback for data-dependent controls getEnabled (btDataSetArrayUpdate, btGroupsModification)
Private Sub RCbDataChosenGetEnabled(control As IRibbonControl, ByRef returnedVal)
    On Error GoTo ErrH:
    returnedVal = False
    If msControlsEnabledTag = "0" Then Exit Sub
    If ThisWorkbook.Maps.ActiveMap Is Nothing Then Exit Sub
    returnedVal = (ThisWorkbook.Maps.ActiveMap.DataShapeTypes.Count > 0)
    Exit Sub
ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mmodCustomRibbon.RCbDataChosenGetEnabled", Err.Description, Erl
End Sub

'--------------
' button : btGroupsModification
'--------------
'Callback for btGroupsModification onAction
Private Sub RCbGroupsModification(control As IRibbonControl)
    On Error GoTo ErrH:
    Dim uf          As Object 'ufGroupsModification or ufGroupsAssignment
    Dim mxUf        As mxUForm
    Dim mxSct       As mxSector
    Dim lSectors    As Long
    With ThisWorkbook.Maps.ActiveMap
        If .UForms Is Nothing Then
            MsgBox GetText("UFM_UFGRMDFY_MSG_TEXT_LOADINGERROR"), vbExclamation
            Exit Sub
        End If
        '-- ufGroupsModification has a fixed number of slots and opens up to that count. Beyond, the
        '   assignment form, one row per top-level sector, within the rows a form can hold
        If .GroupsCount <= ThisWorkbook.Maps.MapsMaxGroupsCountForModifctn Then
            Set uf = New ufGroupsModification
        Else
            For Each mxSct In .Sectors
                If CInt(mxSct.Level) = peLevel1 Then lSectors = lSectors + 1
            Next mxSct
            If lSectors > ThisWorkbook.Maps.MapsMaxSectorsCountForGroupAssignment Then
                MsgBox ThisWorkbook.Maps.MapsLocalizer.GetTextWith("RBN_CSTRIBBN_MSG_TEXT_MAXSECTORSFORASSIGNMENTREACHED", _
                           ThisWorkbook.Maps.MapsMaxSectorsCountForGroupAssignment, lSectors), vbExclamation
                Exit Sub
            End If
            Set uf = New ufGroupsAssignment
        End If
        Set mxUf = New mxUForm
        Set mxUf.UserForm = uf
        Set mxUf.Parent = .UForms
        Set mxUf.ParentMap = ThisWorkbook.Maps.ActiveMap
        .UForms.AddUForm mxUf
    End With
    uf.Show
    Exit Sub
ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mmodCustomRibbon.RCbGroupsModification", Err.Description, Erl
End Sub
'Callback for btGroupsModification getLabel
Private Sub RCbGroupsModificationGetLabel(control As IRibbonControl, ByRef returnedVal)
    returnedVal = GetText("RBN_CSTRIBBN_CTL_LBEL_GROUPSMODIFICATION")
End Sub
'Callback for btGroupsModification getScreentip
Private Sub RCbGroupsModificationGetScreentip(control As IRibbonControl, ByRef returnedVal)
    returnedVal = GetText("RBN_CSTRIBBN_CTL_SCTP_GROUPSMODIFICATION")
End Sub

'--------------
' button : btDataModify
'--------------
'Callback for btDataModify onAction
Private Sub RCbDataModify(control As IRibbonControl)
    On Error GoTo ErrH:
    Dim uf                  As Object 'ufDataChoice
    If ThisWorkbook.Maps.ActiveMap Is Nothing Then
        MsgBox GetText("RBN_CSTRIBBN_MSG_TEXT_INITMAPFIRST"), vbExclamation
        Exit Sub
    Else
        With ThisWorkbook.Maps.ActiveMap
        If Not .UForms Is Nothing Then
        '---- Data sheet used by the map deleted ? -> reload with empty data combos, or leave
            If .DataShapeTypes.Count > 0 And Len(.DataSheetCodeName) > 0 Then
                If Not ThisWorkbook.Maps.MapsSheets.SheetExistsByCodeName(ActiveWorkbook, .DataSheetCodeName) Then
                    If MsgBox(GetText("UFM_UFDCHOIC_MSG_TEXT_DATASHEETDELETED"), vbYesNo + vbExclamation, _
                        GetText("UFM_UFDCHOIC_MSG_TITL_DATASHEETDELETED")) = vbYes Then
                        Set uf = New ufDataChoice
                        uf.Show
                        uf.DataSheetDeleted = True
                    Else
                    '-- Leaves without reloading : Hide (not Unload, unreliable from Activate) returns
                    '   from Show without firing QueryClose, so nothing is persisted
                        MsgBox GetText("UFM_UFDCHOIC_MSG_TEXT_DATASHEETDELETEDABORT"), vbInformation
                        Exit Sub
                    End If
                Else
                    Set uf = New ufDataChoice
                    uf.Show
                    uf.DataSheetDeleted = False
                End If
            Else
                Set uf = New ufDataChoice
                uf.Show
            End If
        Else
            MsgBox GetText("UFM_UFDCHOIC_MSG_TEXT_LOADINGERROR"), vbExclamation
        End If
        End With
    End If
    Exit Sub
ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mmodCustomRibbon.RCbDataModify", Err.Description, Erl
End Sub
'Callback for btDataModify getLabel
Private Sub RCbDataModifyGetLabel(control As IRibbonControl, ByRef returnedVal)
    returnedVal = GetText("RBN_CSTRIBBN_CTL_LBEL_DATAMODIFY")
End Sub
'Callback for btDataModify getScreentip
Private Sub RCbDataModifyGetScreentip(control As IRibbonControl, ByRef returnedVal)
    returnedVal = GetText("RBN_CSTRIBBN_CTL_SCTP_DATAMODIFY")
End Sub

'--------------
' button : btDataSetArrayUpdate
'--------------
'Callback for btDataSetArrayUpdate onAction
Private Sub RCbDataSetArrayUpdate(control As IRibbonControl)
    On Error GoTo ErrH:
    ThisWorkbook.Maps.ActiveMap.UpdateDataAndDShapes
    Exit Sub
ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mmodCustomRibbon.RCbDataSetArrayUpdate", Err.Description, Erl
End Sub
'Callback for btDataSetArrayUpdate getLabel
Private Sub RCbDataSetArrayUpdateGetLabel(control As IRibbonControl, ByRef returnedVal)
    returnedVal = GetText("RBN_CSTRIBBN_CTL_LBEL_DATASETARRAYUPDATE")
End Sub
'Callback for btDataSetArrayUpdate getScreentip
Private Sub RCbDataSetArrayUpdateGetScreentip(control As IRibbonControl, ByRef returnedVal)
    returnedVal = GetText("RBN_CSTRIBBN_CTL_SCTP_DATASETARRAYUPDATE")
End Sub


' Callbacks for map formatting command buttons
'--------------------------
' Group : grMapFormatting
'--------------------------

'--------------
' Group : grMapFormatting
'--------------
'Callback for grMapFormatting getVisible
Private Sub RCbMapFormattingGetVisible(control As IRibbonControl, ByRef returnedVal)
    If ThisWorkbook.Maps Is Nothing Then Exit Sub
    If ThisWorkbook.Maps.ActiveMap Is Nothing Then Exit Sub
    returnedVal = Not ThisWorkbook.Maps.ActiveMap Is Nothing
End Sub
'Callback for grMapFormatting getLabel
Private Sub RCbMapFormattingGetLabel(control As IRibbonControl, ByRef returnedVal)
    returnedVal = GetText("RBN_CSTRIBBN_CTL_LBEL_GRMAPFORMATTING")
End Sub

'--------------
' Button : btShowUfFormatting
'--------------
'Callback for btShowUfFormatting onAction
Private Sub RCbShowUfFormatting(IRControl As IRibbonControl)
    On Error GoTo ErrH:
    Dim uf      As Object 'ufFormatting2
    Dim mxUf    As mxUForm
    Dim bAbort  As Boolean
'---- Aborts if no datatype is choosen
    If ThisWorkbook.Maps.ActiveMap.DataShapeTypes.Count = 0 Then
        MsgBox GetText("RBN_CSTRIBBN_MSG_TEXT_CHOOSEDATATYPESFIRST"), vbExclamation
        bAbort = True
    End If
    If Not ThisWorkbook.Maps.ActiveMap.UForms Is Nothing Then
        If ThisWorkbook.Maps.ActiveMap.UForms.Exists("ufFormatting2") Then Exit Sub
    End If
    If bAbort Then Exit Sub
    If Not ThisWorkbook.Maps.ActiveMap.UForms Is Nothing Then
        Set uf = New ufFormatting2
        Set mxUf = New mxUForm
        Set mxUf.UserForm = uf
        Set mxUf.Parent = ThisWorkbook.Maps.ActiveMap.UForms
        Set mxUf.ParentMap = ThisWorkbook.Maps.ActiveMap
        ThisWorkbook.Maps.ActiveMap.UForms.AddUForm mxUf
        uf.Show
    Else
        MsgBox GetText("UFM_UFFORMTG_MSG_TEXT_LOADINGERROR"), vbExclamation
    End If
    Exit Sub
ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mmodCustomRibbon.RCbShowUfFormatting", Err.Description, Erl
End Sub
'Callback for btShowUfFormatting getLabel
Private Sub RCbShowUfFormattingGetLabel(control As IRibbonControl, ByRef returnedVal)
    returnedVal = GetText("RBN_CSTRIBBN_CTL_LBEL_SHOWUFFORMATTING")
End Sub
'Callback for btShowUfFormatting getScreentip
Private Sub RCbShowUfFormattingGetScreentip(control As IRibbonControl, ByRef returnedVal)
    returnedVal = GetText("RBN_CSTRIBBN_CTL_SCTP_SHOWUFFORMATTING")
End Sub
'Callback for btShowUfFormatting getSupertip
Private Sub RCbShowUfFormattingGetSupertip(control As IRibbonControl, ByRef returnedVal)
    returnedVal = GetText("RBN_CSTRIBBN_CTL_SPTP_SHOWUFFORMATTING")
End Sub

'--------------
' Button : btSaveShapesAttributes
'--------------
'Callback for btSaveShapesAttributes onAction
Private Sub RCbSaveShapesAttributes(IRControl As IRibbonControl)
    On Error GoTo ErrH:
    If ThisWorkbook.Maps.ActiveMap Is Nothing Then Exit Sub
    ThisWorkbook.Maps.ActiveMap.MapShapes.SaveFormattingSnapshot
    InvalidateOneControl "btShowUfReloadShapesAttributes"
    Exit Sub
ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mmodCustomRibbon.RCbSaveShapesAttributes", Err.Description, Erl
End Sub
'Callback for btSaveShapesAttributes getLabel
Private Sub RCbSaveShapesAttributesGetLabel(control As IRibbonControl, ByRef returnedVal)
    returnedVal = GetText("RBN_CSTRIBBN_CTL_LBEL_SAVESHAPESATTRIBUTES")
End Sub
'Callback for btSaveShapesAttributes getScreentip
Private Sub RCbSaveShapesAttributesGetScreentip(control As IRibbonControl, ByRef returnedVal)
    returnedVal = GetText("RBN_CSTRIBBN_CTL_SCTP_SAVESHAPESATTRIBUTES")
End Sub
'Callback for btSaveShapesAttributes getSupertip
Private Sub RCbSaveShapesAttributesGetSupertip(control As IRibbonControl, ByRef returnedVal)
    returnedVal = GetText("RBN_CSTRIBBN_CTL_SPTP_SAVESHAPESATTRIBUTES")
End Sub

'--------------
' Button : btShowUfReloadShapesAttributes
'--------------
'Callback for btShowUfReloadShapesAttributes onAction
Private Sub RCbShowUfReloadShapesAttributes(IRControl As IRibbonControl)
    On Error GoTo ErrH:
    If Not ThisWorkbook.Maps.ActiveMap Is Nothing Then
        Load ufReloadShapesAttributes
        ufReloadShapesAttributes.Show
    Else
        MsgBox GetText("UFM_UFRLDSHP_MSG_TEXT_LOADINGERROR"), vbExclamation
    End If
    Exit Sub
ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mmodCustomRibbon.RCbShowUfReloadShapesAttributes", Err.Description, Erl
End Sub
'Callback for btShowUfReloadShapesAttributes getEnabled
Private Sub RCbShowUfReloadShapesAttributesGetEnabled(control As IRibbonControl, ByRef returnedVal)
    On Error GoTo ErrH:
    RCbDataChosenGetEnabled control, returnedVal
    If returnedVal Then returnedVal = ThisWorkbook.Maps.ActiveMap.MapShapes.HasFormattingSnapshot
    Exit Sub
ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mmodCustomRibbon.RCbShowUfReloadShapesAttributesGetEnabled", Err.Description, Erl
End Sub
'Callback for btShowUfReloadShapesAttributes getLabel
Private Sub RCbShowUfReloadShapesAttributesGetLabel(control As IRibbonControl, ByRef returnedVal)
    returnedVal = GetText("RBN_CSTRIBBN_CTL_LBEL_SHOWUFRELOADSHAPESATTRIBUTES")
End Sub
'Callback for btShowUfReloadShapesAttributes getScreentip
Private Sub RCbShowUfReloadShapesAttributesGetScreentip(control As IRibbonControl, ByRef returnedVal)
    returnedVal = GetText("RBN_CSTRIBBN_CTL_SCTP_SHOWUFRELOADSHAPESATTRIBUTES")
End Sub
'Callback for btShowUfReloadShapesAttributes getSupertip
Private Sub RCbShowUfReloadShapesAttributesGetSupertip(control As IRibbonControl, ByRef returnedVal)
    returnedVal = GetText("RBN_CSTRIBBN_CTL_SPTP_SHOWUFRELOADSHAPESATTRIBUTES")
End Sub


' Callbacks for map objects selection command buttons
'--------------------------
' Group : grMapSelection
'--------------------------

'--------------
' Group : grMapSelection
'--------------
'Callback for grMapSelection getVisible
Private Sub RCbMapSelectionGetVisible(control As IRibbonControl, ByRef returnedVal)
    If ThisWorkbook.Maps Is Nothing Then Exit Sub
    If ThisWorkbook.Maps.ActiveMap Is Nothing Then Exit Sub
    returnedVal = Not ThisWorkbook.Maps.ActiveMap Is Nothing
End Sub
'Callback for grMapSelection getLabel
Private Sub RCbMapSelectionGetLabel(control As IRibbonControl, ByRef returnedVal)
    returnedVal = GetText("RBN_CSTRIBBN_CTL_LBEL_GRMAPSELECTION")
End Sub

'Callback for btSelectionHide onAction
Private Sub RCbSelectionHide(control As IRibbonControl)
    On Error GoTo ErrH:
    Dim oChrtObjct As ChartObject
    Dim mxActvMp As mxMap
    Dim v As Variant
    Dim n As Long
'---- Hides selection depending on the TypeName
    Erase mavSelection
    Set mxActvMp = ThisWorkbook.Maps.ActiveMap
    mxActvMp.MapShapes.MapShapesEventsWatch.SuspendWatching
    Application.ScreenUpdating = False
    Select Case TypeName(Selection)
        Case "Nothing", "Range"
            MsgBox GetText("RBN_CSTRIBBN_MSG_TEXT_NOSELECTION"), vbExclamation
        Case Else
            ReDim mavSelection(0 To 0)
            Select Case TypeName(Selection)
            Case "DrawingObjects"
                ReDim mavSelection(0 To Selection.ShapeRange.Count - 1)
                For Each v In Selection
                    Set mavSelection(n) = v
                    n = n + 1
                Next
                ActiveSheet.Cells(8, 3).Activate
                For Each v In mavSelection
                    SetMapItemVisible mxActvMp, v, False
                Next
            Case "Oval", "Drawing", "TextBox", "Rectangle", "ChartObject"
                Set mavSelection(0) = Selection.ShapeRange(1)
                SetMapItemVisible mxActvMp, mavSelection(0), False
            Case "ChartArea"
                Set oChrtObjct = Selection.Parent.Parent
                Set mavSelection(0) = oChrtObjct
                SetMapItemVisible mxActvMp, oChrtObjct, False
            Case Else
                'Nothing
            End Select
    End Select
    Application.ScreenUpdating = True
    mxActvMp.MapShapes.MapShapesEventsWatch.ResumeWatching
    RefreshControl True, "btSelectionShow" 'Enables btnSelectionShow
    Exit Sub
ErrH:
    Dim lErrN As Long, sErrSrc As String, sErrDesc As String, lErrLine As Long
    lErrN = Err.Number: sErrSrc = Err.Source: sErrDesc = Err.Description: lErrLine = Erl
    On Error Resume Next
    Application.ScreenUpdating = True
    ThisWorkbook.Maps.ActiveMap.MapShapes.MapShapesEventsWatch.ResumeWatching
    On Error GoTo 0
    fmodErrors_DisplayError lErrN, sErrSrc, "mmodCustomRibbon.RCbSelectionHide", sErrDesc, lErrLine
End Sub
'Callback for btSelectionHide getLabel
Private Sub RCbSelectionHideGetLabel(control As IRibbonControl, ByRef returnedVal)
    returnedVal = GetText("RBN_CSTRIBBN_CTL_LBEL_SELECTIONHIDE")
End Sub
'Callback for btSelectionHide getScreentip
Private Sub RCbSelectionHideGetScreentip(control As IRibbonControl, ByRef returnedVal)
    returnedVal = GetText("RBN_CSTRIBBN_CTL_SCTP_SELECTIONHIDE")
End Sub
'Callback for btSelectionHide getSupertip
Private Sub RCbSelectionHideGetSupertip(control As IRibbonControl, ByRef returnedVal)
    returnedVal = GetText("RBN_CSTRIBBN_CTL_SPTP_SELECTIONHIDE")
End Sub
'----------------------------------------------------------
'-- Purpose       : Shows or hides one item of a selection : through the model for a map shape, so that
'                   its visibility cache follows ; directly for any other shape. Refuses to hide the
'                   credits box while the product mention is due
'-- Prerequisites : mxActvMp is the map of the sheet the item sits on
'-- Invoked       : Me>RCbSelectionHide, >RCbSelectionShow, >SelectShapes
'-- Args          : mxActvMp - the active map
'                   oItem    - a Shape or a drawing object (ChartObject, Oval, ...) : both have a Name and a Visible
'                   bVisible - True to show it
'-- N.B           : a map shape's visibility is cached in the model (mxMapShape>Visible), and the callers
'                   suspend the watch that mirrors it : it is written through the model, never on the
'                   shape itself. A map shape the model does not hold raises. The watch refuses the hiding
'                   of the credits box, so the twin refusal lives here
'----------------------------------------------------------
Private Sub SetMapItemVisible( _
    ByVal mxActvMp As mxMap, _
    ByVal oItem As Object, _
    ByVal bVisible As Boolean)
    On Error GoTo ErrH:
    If mxActvMp.MapIDsHandler.IsShapeAMapObject(oItem.Name) Then
        If Not bVisible _
           And mxActvMp.MapIDsHandler.IsShapeACreditsBox(oItem.Name) _
           And ThisWorkbook.Maps.MapsLicence.ProductMentionIsMandatory Then
           MsgBox GetText("MBX_USRWARNG_MSG_TEXT_CANCELCREDITSHIDING"), vbExclamation
            Exit Sub
        End If
        mxActvMp.MapShapes(oItem.Name).Visible = bVisible       'writes the shape too (mxMapShape>Visible)
    Else
        oItem.Visible = bVisible
    End If
    Exit Sub
ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mmodCustomRibbon.SetMapItemVisible", Err.Description, Erl
End Sub

'--------------
' Button : btSelectionShow
'--------------
'Callback for btSelectionShow onAction
Private Sub RCbSelectionShow(control As IRibbonControl)
    On Error GoTo ErrH:
    Dim mxActvMp As mxMap
    Dim v As Variant
    If Not fmodArraysFunctions.IsArrayEmpty(mavSelection) Then
        Set mxActvMp = ThisWorkbook.Maps.ActiveMap
        mxActvMp.MapShapes.MapShapesEventsWatch.SuspendWatching
        Application.ScreenUpdating = False
        For Each v In mavSelection
            SetMapItemVisible mxActvMp, v, True
        Next
        Erase mavSelection
        Application.ScreenUpdating = True
        mxActvMp.MapShapes.MapShapesEventsWatch.ResumeWatching
        RefreshControl False, "btSelectionShow" 'Disables btnSelectionShow
    End If
    Exit Sub
ErrH:
    Dim lErrN As Long, sErrSrc As String, sErrDesc As String, lErrLine As Long
    lErrN = Err.Number: sErrSrc = Err.Source: sErrDesc = Err.Description: lErrLine = Erl
    On Error Resume Next
    Application.ScreenUpdating = True
    ThisWorkbook.Maps.ActiveMap.MapShapes.MapShapesEventsWatch.ResumeWatching
    On Error GoTo 0
    fmodErrors_DisplayError lErrN, sErrSrc, "mmodCustomRibbon.RCbSelectionShow", sErrDesc, lErrLine
End Sub
'Callback for btSelectionShow getEnabled
Private Sub RCbSelectionShowGetEnabled(control As IRibbonControl, ByRef Enabled)
    Enabled = mbEnabled
End Sub
'Callback for btSelectionShow getLabel
Private Sub RCbSelectionShowGetLabel(control As IRibbonControl, ByRef returnedVal)
    returnedVal = GetText("RBN_CSTRIBBN_CTL_LBEL_SELECTIONSHOW")
End Sub
'Callback for btSelectionShow getScreentip
Private Sub RCbSelectionShowGetScreentip(control As IRibbonControl, ByRef returnedVal)
    returnedVal = GetText("RBN_CSTRIBBN_CTL_SCTP_SELECTIONSHOW")
End Sub
'Callback for btSelectionShow getSupertip
Private Sub RCbSelectionShowGetSupertip(control As IRibbonControl, ByRef returnedVal)
    returnedVal = GetText("RBN_CSTRIBBN_CTL_SPTP_SELECTIONSHOW")
End Sub

'--------------
' Dynamic menu : DynMenuBySect
'--------------
'Callback for dynamic menu DynMenuBySect getContent
Private Sub RCbDynMenuSelectBySect(ctl As IRibbonControl, ByRef content)
    On Error GoTo ErrH:
    If ThisWorkbook.Maps.ActiveMap.Grouped Then ThisWorkbook.Maps.ActiveMap.MapFormatter.UnGroupShapes
    miMenuSelectionOption = meCTL_CSTMNU_BTNOPTN_SLCTBYSECT
    content = SelectBySectXMLBuilder
    Exit Sub
ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mmodCustomRibbon.RCbDynMenuSelectBySect", Err.Description, Erl
End Sub
'Callback for DynMenuBySect getLabel
Private Sub RCbDynMenuSelectBySectGetLabel(control As IRibbonControl, ByRef returnedVal)
    returnedVal = GetText("RBN_CSTRIBBN_CTL_LBEL_DYNMENUSELECTBYSECT")
End Sub

'--------------
' Dynamic menu : DynMenuByLvl
'--------------
'Callback for dynamic menu DynMenuByLvl getContent
Private Sub RCbDynMenuSelectByLvl(ctl As IRibbonControl, ByRef content)
    On Error GoTo ErrH:
    ThisWorkbook.Maps.ActiveMap.MapFormatter.UnGroupShapes
    miMenuSelectionOption = meCTL_CSTMNU_BTNOPTN_SLCTBYLEVL
    content = SelectByLvlXMLBuilder
    Exit Sub
ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mmodCustomRibbon.RCbDynMenuSelectByLvl", Err.Description, Erl
End Sub
'Callback for DynMenuByLvl getLabel
Private Sub RCbDynMenuSelectByLvlGetLabel(control As IRibbonControl, ByRef returnedVal)
    returnedVal = GetText("RBN_CSTRIBBN_CTL_LBEL_DYNMENUSELECTBYLVL")
End Sub

'--------------
' Dynamic menu : DynMenuByType
'--------------
'Callback for dynamic menu DynMenuByType getContent
Private Sub RCbDynMenuSelectByType(ctl As IRibbonControl, ByRef content)
    On Error GoTo ErrH:
    If Not ThisWorkbook.Maps.ActiveMap.SectorShapes Is Nothing Then
        ThisWorkbook.Maps.ActiveMap.MapFormatter.UnGroupShapes
        content = SelectByTypeXMLBuilder
    End If
    Exit Sub
ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mmodCustomRibbon.RCbDynMenuSelectByType", Err.Description, Erl
End Sub
'Callback for DynMenuByRepType getLabel
Private Sub RCbDynMenuSelectByTypeGetLabel(control As IRibbonControl, ByRef returnedVal)
    returnedVal = GetText("RBN_CSTRIBBN_CTL_LBEL_DYNMENUSELECTBYTYPE")
End Sub

'----------------------------------------------------------
'-- Purpose : Calls selection procedure when a dynamic selection menu is clicked
'----------------------------------------------------------
Private Sub SelectionBy(IRControl As IRibbonControl)
    On Error GoTo ErrH:
    SelectShapes IRControl
    Exit Sub
ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mmodCustomRibbon.SelectionBy", Err.Description, Erl
End Sub


' Callbacks for map grouping command buttons
'--------------------------
' Group : grMapGrouping
'--------------------------

'--------------
' Group : grMapGrouping
'--------------
'Callback for grMapGrouping getVisible
Private Sub RCbMapGroupingGetVisible(control As IRibbonControl, ByRef returnedVal)
    If ThisWorkbook.Maps Is Nothing Then Exit Sub
    If ThisWorkbook.Maps.ActiveMap Is Nothing Then Exit Sub
    returnedVal = Not ThisWorkbook.Maps.ActiveMap Is Nothing
End Sub
'Callback for grMapGrouping getLabel
Private Sub RCbMapGroupingGetLabel(control As IRibbonControl, ByRef returnedVal)
    returnedVal = GetText("RBN_CSTRIBBN_CTL_LBEL_GRMAPGROUPING")
End Sub

'--------------
' Button : btGroupMap
'--------------
'Callback for btGroupMap onAction
Private Sub RCbGroupMap(IRControl As IRibbonControl)
    On Error GoTo ErrH:
    With ThisWorkbook.Maps.ActiveMap
        If .Grouped Then
            MsgBox GetText("MBX_USRINFOS_MSG_TEXT_MAPALREADYGROUPED"), vbInformation, GetText("MBX_USRWARNG_MSG_TITL_MAPGROUPING")
            Exit Sub
        End If
        .MapFormatter.GroupShapes
    End With
    MsgBox GetText("MBX_USRINFOS_MSG_TEXT_MAPGROUPED"), vbInformation, GetText("MBX_USRWARNG_MSG_TITL_MAPGROUPING")
    Exit Sub
ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mmodCustomRibbon.RCbGroupMap", Err.Description, Erl
End Sub
'Callback for btGroupMap getLabel
Private Sub RCbGroupMapGetLabel(control As IRibbonControl, ByRef returnedVal)
    returnedVal = GetText("RBN_CSTRIBBN_CTL_LBEL_GROUPMAP")
End Sub
'Callback for btGroupMap getScreentip
Private Sub RCbGroupMapGetScreentip(control As IRibbonControl, ByRef returnedVal)
    returnedVal = GetText("RBN_CSTRIBBN_CTL_SCTP_GROUPMAP")
End Sub
'Callback for btGroupMap getSupertip
Private Sub RCbGroupMapGetSupertip(control As IRibbonControl, ByRef returnedVal)
    returnedVal = GetText("RBN_CSTRIBBN_CTL_SPTP_GROUPMAP")
End Sub

'--------------
' Button : btUngroupMap
'--------------
'Callback for btUngroupMap onAction
Private Sub RCbUngroupMap(IRControl As IRibbonControl)
    On Error GoTo ErrH:
    With ThisWorkbook.Maps.ActiveMap
        If Not .Grouped Then
            MsgBox GetText("MBX_USRINFOS_MSG_TEXT_MAPALREADYUNGROUPED"), vbInformation, GetText("MBX_USRWARNG_MSG_TITL_MAPGROUPING")
            Exit Sub
        End If
        .MapFormatter.UnGroupShapes
    End With
    MsgBox GetText("MBX_USRINFOS_MSG_TEXT_MAPUNGROUPED"), vbInformation, GetText("MBX_USRWARNG_MSG_TITL_MAPGROUPING")
    Exit Sub
ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mmodCustomRibbon.RCbUngroupMap", Err.Description, Erl
End Sub
'Callback for btUngroupMap getLabel
Private Sub RCbUngroupMapGetLabel(control As IRibbonControl, ByRef returnedVal)
    returnedVal = GetText("RBN_CSTRIBBN_CTL_LBEL_UNGROUPMAP")
End Sub
'Callback for btUngroupMap getScreentip
Private Sub RCbUngroupMapGetScreentip(control As IRibbonControl, ByRef returnedVal)
    returnedVal = GetText("RBN_CSTRIBBN_CTL_SCTP_UNGROUPMAP")
End Sub
'Callback for btUngroupMap getSupertip
Private Sub RCbUngroupMapGetSupertip(control As IRibbonControl, ByRef returnedVal)
    returnedVal = GetText("RBN_CSTRIBBN_CTL_SPTP_UNGROUPMAP")
End Sub

'--------------
' ToggleButton : tgSelectionPane
'--------------
'----------------------------------------------------------
'-- Purpose       : Opens or closes the selection pane : the native command's twin, labelled in the
'                   interface language (the native button follows Office's language)
'-- Prerequisites : none
'-- Invoked       : customUI onAction (tgSelectionPane)
'-- Args          : control - the ribbon control ; pressed - the state asked for
'-- N.B           : a user action : the watcher notes it for the sheet (mxMaps>NoteSelectionPaneState)
'----------------------------------------------------------
Private Sub RCbSelectionPaneOnAction(control As IRibbonControl, pressed As Boolean)
    On Error GoTo ErrH:
    ThisWorkbook.Maps.SelectionPaneCommandBar.Visible = pressed
    Exit Sub
ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mmodCustomRibbon.RCbSelectionPaneOnAction", Err.Description, Erl
End Sub
'Callback for tgSelectionPane getPressed
Private Sub RCbSelectionPaneGetPressed(control As IRibbonControl, ByRef returnedVal)
    On Error GoTo ErrH:
    returnedVal = False
    If ThisWorkbook.Maps Is Nothing Then Exit Sub
    returnedVal = ThisWorkbook.Maps.IsSelectionPaneVisible
    Exit Sub
ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mmodCustomRibbon.RCbSelectionPaneGetPressed", Err.Description, Erl
End Sub
'Callback for tgSelectionPane getLabel
Private Sub RCbSelectionPaneGetLabel(control As IRibbonControl, ByRef returnedVal)
    returnedVal = GetText("RBN_CSTRIBBN_CTL_LBEL_SELECTIONPANE")
End Sub
'Callback for tgSelectionPane getScreentip
Private Sub RCbSelectionPaneGetScreentip(control As IRibbonControl, ByRef returnedVal)
    returnedVal = GetText("RBN_CSTRIBBN_CTL_SCTP_SELECTIONPANE")
End Sub
'Callback for tgSelectionPane getSupertip
Private Sub RCbSelectionPaneGetSupertip(control As IRibbonControl, ByRef returnedVal)
    returnedVal = GetText("RBN_CSTRIBBN_CTL_SPTP_SELECTIONPANE")
End Sub



' Callbacks for map formatting command buttons
'--------------------------
' Group : grMapLayout
'--------------------------

'--------------
' Group : grMapLayout
'--------------
'Callback for grMapLayout getVisible
Private Sub RCbMapLayoutGetVisible(control As IRibbonControl, ByRef returnedVal)
    If ThisWorkbook.Maps Is Nothing Then Exit Sub
    If ThisWorkbook.Maps.ActiveMap Is Nothing Then Exit Sub
    returnedVal = Not ThisWorkbook.Maps.ActiveMap Is Nothing
End Sub
'Callback for grMapLayout getLabel
Private Sub RCbMapLayoutGetLabel(control As IRibbonControl, ByRef returnedVal)
    returnedVal = GetText("RBN_CSTRIBBN_CTL_LBEL_GRMAPLAYOUT")
End Sub

'--------------
' DropDown : ddMapLayoutPaperSize
'--------------
'Callback for ddMapLayoutPaperSize onAction
Private Sub RCbMapLayoutPaperSize(control As IRibbonControl, id As String, index As Integer)
    On Error GoTo ErrH:
Dim av As Variant
    If ThisWorkbook.Maps.ActiveMap Is Nothing Then Exit Sub
    With ThisWorkbook.Maps
        av = .MapsPaperFormats.GetSupportedList
        With .ActiveMap
            .LegendShapes.OnZonePositionChanged
            With .MapLayout
            .PaperSize = CLng(av(index))
            .SetPrintArea
            .SaveSettingsMapLayout
            End With
        End With
    End With
    Exit Sub
ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mmodCustomRibbon.RCbMapLayoutPaperSize", Err.Description, Erl
End Sub
'Callback for ddMapLayoutPaperSize getLabel
Private Sub RCbMapLayoutPaperSizeGetLabel(control As IRibbonControl, ByRef returnedVal)
    returnedVal = GetText("RBN_CSTRIBBN_CTL_LBEL_PAPERSIZE")
End Sub
'Callback for ddMapLayoutPaperSize getScreentip
Private Sub RCbMapLayoutPaperSizeGetScreentip(control As IRibbonControl, ByRef returnedVal)
    returnedVal = GetText("RBN_CSTRIBBN_CTL_SCTP_PAPERSIZE")
End Sub
'Callback for ddMapLayoutPaperSize getSupertip
Private Sub RCbMapLayoutPaperSizeGetSupertip(control As IRibbonControl, ByRef returnedVal)
    returnedVal = GetText("RBN_CSTRIBBN_CTL_SPTP_PAPERSIZE")
End Sub
'Callback for ddMapLayoutPaperSize getItemCount
Private Sub RCbMapLayoutPaperSizeGetItemCount(control As IRibbonControl, ByRef returnedVal)
    returnedVal = UBound(ThisWorkbook.Maps.MapsPaperFormats.GetSupportedList) + 1
End Sub
'Callback for ddMapLayoutPaperSize getItemID
Private Sub RCbMapLayoutPaperSizeGetItemID(control As IRibbonControl, ByVal index As Integer, ByRef id)
    Dim av As Variant
    av = ThisWorkbook.Maps.MapsPaperFormats.GetSupportedList
    id = "ItPaperSize" & ThisWorkbook.Maps.MapsPaperFormats.GetLabel(CLng(av(index)))
End Sub
'Callback for ddMapLayoutPaperSize getItemLabel
Private Sub RCbMapLayoutPaperSizeGetItemLabel(control As IRibbonControl, ByVal index As Integer, ByRef returnedVal)
    Dim av As Variant
    av = ThisWorkbook.Maps.MapsPaperFormats.GetSupportedList
    returnedVal = ThisWorkbook.Maps.MapsPaperFormats.GetLabel(CLng(av(index)))
End Sub
'Callback for ddMapLayoutPaperSize getSelectedItemID
Private Sub RCbMapLayoutPaperSizeGetSelectedItemID(control As IRibbonControl, ByRef returnedVal)
    returnedVal = "ItPaperSizeA4"
    If ThisWorkbook.Maps.ActiveMap Is Nothing Then Exit Sub
    If ThisWorkbook.Maps.ActiveMap.MapLayout Is Nothing Then Exit Sub
    If Len(ThisWorkbook.Maps.ActiveMap.MapLayout.PaperSize) = 0 Then Exit Sub
    returnedVal = "ItPaperSize" & ThisWorkbook.Maps.MapsPaperFormats.GetLabel( _
                    CLng(ThisWorkbook.Maps.ActiveMap.MapLayout.PaperSize))
End Sub

'--------------
' ToggleButton : tgMapLayoutOrientation
'--------------
'Callback for tgMapLayoutOrientation onAction
Private Sub RCbMapLayoutOrientation(control As IRibbonControl, ByVal pressed As Boolean)
    On Error GoTo ErrH:
    Dim bWasGrouped As Boolean
    If ThisWorkbook.Maps.ActiveMap Is Nothing Then Exit Sub
    With ThisWorkbook.Maps.ActiveMap
    bWasGrouped = .Grouped
    .MapLayout.Orientation = IIf(pressed, xlLandscape, xlPortrait)
    .LegendShapes.OnZonePositionChanged
    If bWasGrouped Then .MapFormatter.GroupShapes
    .MapLayout.SaveSettingsMapLayout
    End With
    InvalidateOneControl "tgMapLayoutOrientation"
    Exit Sub
ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mmodCustomRibbon.RCbMapLayoutOrientation", Err.Description, Erl
End Sub
'Callback for tgMapLayoutOrientation getLabel
Private Sub RCbMapLayoutOrientationGetLabel(control As IRibbonControl, ByRef returnedVal)
    On Error GoTo ErrH:
    returnedVal = GetText("RBN_CSTRIBBN_CTL_LBEL_ORIENTATIONPORTRAIT")   'N.B: default
    If ThisWorkbook.Maps.ActiveMap Is Nothing Then Exit Sub
    If ThisWorkbook.Maps.ActiveMap.MapLayout Is Nothing Then Exit Sub
    If Len(ThisWorkbook.Maps.ActiveMap.MapLayout.Orientation) = 0 Then Exit Sub   'half-init -> stays on the default
    If CLng(ThisWorkbook.Maps.ActiveMap.MapLayout.Orientation) = xlLandscape Then
        returnedVal = GetText("RBN_CSTRIBBN_CTL_LBEL_ORIENTATIONLANDSCAPE")
    End If
    Exit Sub
ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mmodCustomRibbon.RCbMapLayoutOrientationGetLabel", Err.Description, Erl
End Sub
'Callback for tgMapLayoutOrientation getScreentip
Private Sub RCbMapLayoutOrientationGetScreentip(control As IRibbonControl, ByRef returnedVal)
    returnedVal = GetText("RBN_CSTRIBBN_CTL_SCTP_ORIENTATION")
End Sub
'Callback for tgMapLayoutOrientation getSupertip
Private Sub RCbMapLayoutOrientationGetSupertip(control As IRibbonControl, ByRef returnedVal)
    returnedVal = GetText("RBN_CSTRIBBN_CTL_SPTP_ORIENTATION")
End Sub
'Callback for tgMapLayoutOrientation getPressed
Private Sub RCbMapLayoutOrientationGetPressed(control As IRibbonControl, ByRef returnedVal)
    On Error GoTo ErrH:
    returnedVal = "PageOrientationPortrait"   'default
    If ThisWorkbook.Maps.ActiveMap Is Nothing Then Exit Sub
    If ThisWorkbook.Maps.ActiveMap.MapLayout Is Nothing Then Exit Sub
    If Len(ThisWorkbook.Maps.ActiveMap.MapLayout.Orientation) = 0 Then Exit Sub
    returnedVal = (CLng(ThisWorkbook.Maps.ActiveMap.MapLayout.Orientation) = xlLandscape) 'N.B: True = Landscape
    Exit Sub
ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mmodCustomRibbon.RCbMapLayoutOrientationGetPressed", Err.Description, Erl
End Sub
'Callback for tgMapLayoutOrientation getImage
Private Sub RCbMapLayoutOrientationGetImage(control As IRibbonControl, ByRef returnedVal)
    On Error GoTo ErrH:
    returnedVal = "PageOrientationPortrait"   'default
    If ThisWorkbook.Maps.ActiveMap Is Nothing Then Exit Sub
    If ThisWorkbook.Maps.ActiveMap.MapLayout Is Nothing Then Exit Sub
    If Len(ThisWorkbook.Maps.ActiveMap.MapLayout.Orientation) = 0 Then Exit Sub
    If CLng(ThisWorkbook.Maps.ActiveMap.MapLayout.Orientation) = xlLandscape Then
        returnedVal = "PageOrientationLandscape"
    Else
        returnedVal = "PageOrientationPortrait"
    End If
    Exit Sub
ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mmodCustomRibbon.RCbMapLayoutOrientationGetImage", Err.Description, Erl
End Sub

'--------------
' DropDown : ddMapLayoutLegendPos
'--------------
'Callback for ddMapLayoutLegendPos onAction
Private Sub RCbMapLayoutLegendPos(control As IRibbonControl, id As String, index As Integer)
    On Error GoTo ErrH:
    With ThisWorkbook.Maps.ActiveMap.MapLayout
    Select Case id
        Case "ItLegendPosLeft":   .LegendZonePosition = peOBJ_LGDSHP_ZNPOSTN_LEFT
        Case "ItLegendPosRight":  .LegendZonePosition = peOBJ_LGDSHP_ZNPOSTN_RIGHT
        Case "ItLegendPosTop":    .LegendZonePosition = peOBJ_LGDSHP_ZNPOSTN_TOP
        Case "ItLegendPosBottom": .LegendZonePosition = peOBJ_LGDSHP_ZNPOSTN_BOTTOM
    End Select
    .SetPrintArea
    .SaveSettingsMapLayout
    End With
    Exit Sub
ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mmodCustomRibbon.RCbMapLayoutLegendPos", Err.Description, Erl
End Sub
'Callback for ddMapLayoutLegendPos getLabel
Private Sub RCbMapLayoutLegendPosGetLabel(control As IRibbonControl, ByRef returnedVal)
    returnedVal = GetText("RBN_CSTRIBBN_CTL_LBEL_LEGENDPOS")
End Sub
'Callback for ddMapLayoutLegendPos getScreentip
Private Sub RCbMapLayoutLegendPosGetScreentip(control As IRibbonControl, ByRef returnedVal)
    returnedVal = GetText("RBN_CSTRIBBN_CTL_SCTP_LEGENDPOS")
End Sub
'Callback for ddMapLayoutLegendPos getSupertip
Private Sub RCbMapLayoutLegendPosGetSupertip(control As IRibbonControl, ByRef returnedVal)
    returnedVal = GetText("RBN_CSTRIBBN_CTL_SPTP_LEGENDPOS")
End Sub
'Callback for ddMapLayoutLegendPos getItemCount
Private Sub RCbMapLayoutLegendPosGetItemCount(control As IRibbonControl, ByRef returnedVal)
    returnedVal = peOBJ_LGDSHP_ZNPOSTN_BOTTOM 'N.B: =4 =cardinal of legend positions
End Sub
'Callback for ddMapLayoutLegendPos getItemID
Private Sub RCbMapLayoutLegendPosGetItemID(control As IRibbonControl, ByVal index As Integer, ByRef id)
    id = GetLegendPosItemID(index)
End Sub
'Callback for ddMapLayoutLegendPos getItemLabel
Private Sub RCbMapLayoutLegendPosGetItemLabel(control As IRibbonControl, ByVal index As Integer, ByRef returnedVal)
    returnedVal = GetText(GetLegendPosItemI18nKey(index))
End Sub
'Callback for ddMapLayoutLegendPos getSelectedItemID
Private Sub RCbMapLayoutLegendPosGetSelectedItemID(control As IRibbonControl, ByRef returnedVal)
    returnedVal = "ItLegendPosRight"   'N.B:default
    If ThisWorkbook.Maps.ActiveMap Is Nothing Then Exit Sub
    If ThisWorkbook.Maps.ActiveMap.MapLayout Is Nothing Then Exit Sub
    Select Case ThisWorkbook.Maps.ActiveMap.MapLayout.LegendZonePosition
        Case peOBJ_LGDSHP_ZNPOSTN_LEFT:   returnedVal = "ItLegendPosLeft"
        Case peOBJ_LGDSHP_ZNPOSTN_RIGHT:  returnedVal = "ItLegendPosRight"
        Case peOBJ_LGDSHP_ZNPOSTN_TOP:    returnedVal = "ItLegendPosTop"
        Case peOBJ_LGDSHP_ZNPOSTN_BOTTOM: returnedVal = "ItLegendPosBottom"
    End Select
End Sub
'----------------------------------------------------------
'-- Purpose : Returns the item ID of the legend position dropdown according to the index
'----------------------------------------------------------
Private Function GetLegendPosItemID(ByVal i As Integer) As String
    Select Case i
        Case 0: GetLegendPosItemID = "ItLegendPosLeft"
        Case 1: GetLegendPosItemID = "ItLegendPosRight"
        Case 2: GetLegendPosItemID = "ItLegendPosTop"
        Case 3: GetLegendPosItemID = "ItLegendPosBottom"
    End Select
End Function
'----------------------------------------------------------
'-- Purpose : Returns the i18n key of the legend position dropdown according to the index
'----------------------------------------------------------
Private Function GetLegendPosItemI18nKey(ByVal i As Integer) As String
    Select Case i
        Case 0: GetLegendPosItemI18nKey = "RBN_CSTRIBBN_CTL_VLUE_LEGENDPOSLEFT"
        Case 1: GetLegendPosItemI18nKey = "RBN_CSTRIBBN_CTL_VLUE_LEGENDPOSRIGHT"
        Case 2: GetLegendPosItemI18nKey = "RBN_CSTRIBBN_CTL_VLUE_LEGENDPOSTOP"
        Case 3: GetLegendPosItemI18nKey = "RBN_CSTRIBBN_CTL_VLUE_LEGENDPOSBOTTOM"
    End Select
End Function

'--------------
' Button : btMapLayoutLegendRelayout
'--------------
'Callback for btMapLayoutLegendRelayout onAction
Private Sub RCbMapLayoutLegendRelayout(control As IRibbonControl)
    On Error GoTo ErrH:
    ThisWorkbook.Maps.ActiveMap.LegendShapes.OnZonePositionChanged
    Exit Sub
ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mmodCustomRibbon.RCbMapLayoutLegendRelayout", Err.Description, Erl
End Sub
'Callback for btMapLayoutLegendRelayout getLabel
Private Sub RCbMapLayoutLegendRelayoutGetLabel(control As IRibbonControl, ByRef returnedVal)
    returnedVal = GetText("RBN_CSTRIBBN_CTL_LBEL_RELAYOUT")
End Sub
'Callback for btMapLayoutLegendRelayout getScreentip
Private Sub RCbMapLayoutLegendRelayoutGetScreentip(control As IRibbonControl, ByRef returnedVal)
    returnedVal = GetText("RBN_CSTRIBBN_CTL_SCTP_RELAYOUT")
End Sub
'Callback for btMapLayoutLegendRelayout getSupertip
Private Sub RCbMapLayoutLegendRelayoutGetSupertip(control As IRibbonControl, ByRef returnedVal)
    returnedVal = GetText("RBN_CSTRIBBN_CTL_SPTP_RELAYOUT")
End Sub
'----------------------------------------------------------
'-- Purpose : Returns True if the legend controls are enabled, False otherwise
'----------------------------------------------------------
Private Sub RCbLegendControlsGetEnabled(control As IRibbonControl, ByRef Enabled)
    Enabled = False
        If msControlsEnabledTag = "0" Then Exit Sub
    If ThisWorkbook.Maps Is Nothing Then Exit Sub
    If ThisWorkbook.Maps.ActiveMap Is Nothing Then Exit Sub
    If ThisWorkbook.Maps.ActiveMap.LegendShapes Is Nothing Then Exit Sub
    Enabled = (ThisWorkbook.Maps.ActiveMap.LegendShapes.Count > 0)
End Sub


' Callbacks for map language controls
'--------------------------
' Group : grMxLanguage
'--------------------------

'Callback for grMxLanguage getLabel
Private Sub RCbGrMxLanguageGetLabel(control As IRibbonControl, ByRef returnedVal)
    returnedVal = GetText("RBN_CSTRIBBN_CTL_LBEL_GRMXLANGUAGE")
End Sub

'--------------
' DropDown : ddMxLanguage
'--------------
'Callback for ddMxLanguage onAction
Private Sub RCbMxLanguage(control As IRibbonControl, id As String, index As Integer)
    On Error GoTo ErrH:
Dim sLang As String
    sLang = Mid$(id, Len("ItLang") + 1)          ' "ItLang1036" -> "1036"
    ThisWorkbook.Maps.MapsLibraries.SaveUserSetting peOBJ_MXTPES_LIBSTNG_LANGUAGEID, sLang
    ThisWorkbook.Maps.MapsLocalizer.Language = sLang
'---- the index caches the sources' localized labels. They resolve through the interface language :
'     the index reads on a bare wrapper, whose Parent is Nothing, so Localize falls back on
'     MapsLocalizer.Language. The map-language dropdown never reaches that path and must not
'     invalidate - it would rebuild the index for nothing
    ThisWorkbook.Maps.MapsSourcesSearch.Invalidate
    InvalidateRibbon   ' replay every getLabel in the new language
    Exit Sub
ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mmodCustomRibbon.RCbMxLanguage", Err.Description, Erl
End Sub
'Callback for ddMxLanguage getLabel
Private Sub RCbMxLanguageGetLabel(control As IRibbonControl, ByRef returnedVal)
    returnedVal = GetText("RBN_CSTRIBBN_CTL_LBEL_MXLANGUAGE")
End Sub
'Callback for ddMxLanguage getItemCount
Private Sub RCbMxLanguageGetItemCount(control As IRibbonControl, ByRef returnedVal)
    returnedVal = ThisWorkbook.Maps.MapsLocalizer.LocalizedStringsTable.Count
End Sub
'Callback for ddMxLanguage getItemID
Private Sub RCbMxLanguageGetItemID(control As IRibbonControl, ByVal index As Integer, ByRef id)
    Dim av As Variant: av = ThisWorkbook.Maps.MapsLocalizer.LocalizedStringsTable.ListsKeys
    id = "ItLang" & CStr(av(index))
End Sub
'Callback for ddMxLanguage getItemLabel
Private Sub RCbMxLanguageGetItemLabel(control As IRibbonControl, ByVal index As Integer, ByRef returnedVal)
    Dim av As Variant: av = ThisWorkbook.Maps.MapsLocalizer.LocalizedStringsTable.ListsKeys
    returnedVal = ThisWorkbook.Maps.MapsLocalizer.GetLanguageLabel(CStr(av(index)))
End Sub
'Callback for ddMxLanguage getSelectedItemID
Private Sub RCbMxLanguageGetSelectedItemID(control As IRibbonControl, ByRef returnedVal)
    returnedVal = "ItLang" & ThisWorkbook.Maps.MapsLocalizer.Language
End Sub

'--------------
' DropDown : ddMapLanguage
'--------------
'Callback for ddMapLanguage onAction
Private Sub RCbMapLanguage(control As IRibbonControl, id As String, index As Integer)
    On Error GoTo ErrH:
    Dim sLang As String
    If ThisWorkbook.Maps.ActiveMap Is Nothing Then Exit Sub
    sLang = Mid$(id, Len("ItMapLang") + 1)
    If sLang = ThisWorkbook.Maps.ActiveMap.Language Then Exit Sub 'no change : nothing to relabel, the source may be out of reach
    With ThisWorkbook.Maps.ActiveMap
        .Language = sLang 'sets the map-labels language
        .MapBackupSheet.SaveSettingsMapLanguage sLang 'persists the choice
        .RelabelMap
    End With
    InvalidateOneControl "ddMapLanguage"
    Exit Sub
ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mmodCustomRibbon.RCbMapLanguage", Err.Description, Erl
End Sub
'Callback for ddMapLanguage getLabel
Private Sub RCbMapLanguageGetLabel(control As IRibbonControl, ByRef returnedVal)
    returnedVal = GetText("RBN_CSTRIBBN_CTL_LBEL_MXMAPLANGUAGE")
End Sub
'Callback for ddMapLanguage getEnabled
Private Sub RCbMapLanguageGetEnabled(control As IRibbonControl, ByRef returnedVal)
    returnedVal = False
    If msControlsEnabledTag = "0" Then Exit Sub
    If ThisWorkbook.Maps Is Nothing Then Exit Sub
    If ActiveSheet Is Nothing Then Exit Sub
    returnedVal = ThisWorkbook.Maps.MapsSheets.IsAMapSheet(ActiveSheet.CodeName)   'visible only when the active sheet is a map sheet
End Sub
'Callback for ddMapLanguage getItemCount
Private Sub RCbMapLanguageGetItemCount(control As IRibbonControl, ByRef returnedVal)
    Dim av As Variant
    av = ActiveMapLanguages()
    returnedVal = 0
    If IsArray(av) Then returnedVal = UBound(av) - LBound(av) + 1
End Sub
'Callback for ddMapLanguage getItemID
Private Sub RCbMapLanguageGetItemID(control As IRibbonControl, ByVal index As Integer, ByRef id)
    Dim av As Variant
    av = ActiveMapLanguages()
    id = "ItMapLang" & CStr(av(index))
End Sub
'Callback for ddMapLanguage getItemLabel
Private Sub RCbMapLanguageGetItemLabel(control As IRibbonControl, ByVal index As Integer, ByRef returnedVal)
    Dim av As Variant
    av = ActiveMapLanguages()
    returnedVal = ThisWorkbook.Maps.MapsLocalizer.GetLanguageLabel(CStr(av(index)))
End Sub
'Callback for ddMapLanguage getSelectedItemID
Private Sub RCbMapLanguageGetSelectedItemID(control As IRibbonControl, ByRef returnedVal)
    If ThisWorkbook.Maps.ActiveMap Is Nothing Then Exit Sub
    returnedVal = "ItMapLang" & ThisWorkbook.Maps.ActiveMap.Language
End Sub
'----------------------------------------------------------
'-- Purpose : Returns the list of available languages for the active map
'----------------------------------------------------------
Private Function ActiveMapLanguages() As Variant
    On Error GoTo ErrH:
    If ThisWorkbook.Maps.ActiveMap Is Nothing Then Exit Function
    '-- during the map-drawing window the ActiveMap is a not-yet-bound embryo : no languages yet
    If ThisWorkbook.Maps.MapDrawingInProgress Then Exit Function
    With ThisWorkbook.Maps
    ActiveMapLanguages = .MapsLocalizer.GetMapAvailableLanguages(.ActiveMap)
    End With
    Exit Function
ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mmodCustomRibbon.ActiveMapLanguages", Err.Description, Erl
End Function

'--------------
' Button : btFinalizeLocalizedStrings
'--------------
'Callback for btFinalizeLocalizedStrings onAction
Private Sub RCbFinalizeLocalizedStrings(control As IRibbonControl)
    On Error GoTo ErrH:
    ThisWorkbook.Maps.MapsLocalizer.FinalizeLocalizedStrings
    InvalidateRibbon
    Exit Sub
ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mmodCustomRibbon.RCbFinalizeLocalizedStrings", Err.Description, Erl
End Sub
'Callback for btFinalizeLocalizedStrings getLabel
Private Sub RCbFinalizeLocalizedStringsGetLabel(control As IRibbonControl, ByRef returnedVal)
    returnedVal = GetText("RBN_CSTRIBBN_CTL_LBEL_FINALIZELOCSTR")
End Sub
'Callback for btFinalizeLocalizedStrings getVisible
Private Sub RCbFinalizeLocalizedStringsGetVisible(control As IRibbonControl, ByRef returnedVal)
    returnedVal = False
    If ThisWorkbook.Maps Is Nothing Then Exit Sub
    returnedVal = ThisWorkbook.IsDevBuild _
                  And ThisWorkbook.Maps.MapsLocalizer.IsLocalizedStringsBeingEdited
End Sub
'Callback for btFinalizeLocalizedStrings getScreentip
Private Sub RCbFinalizeLocalizedStringsGetScreentip(control As IRibbonControl, ByRef returnedVal)
    returnedVal = GetText("RBN_CSTRIBBN_CTL_SCTP_FINALIZELOCSTR")
End Sub
'Callback for btFinalizeLocalizedStrings getSupertip
Private Sub RCbFinalizeLocalizedStringsGetSupertip(control As IRibbonControl, ByRef returnedVal)
    returnedVal = GetText("RBN_CSTRIBBN_CTL_SPTP_FINALIZELOCSTR")
End Sub


'----------------------------------------------------------
' Callbacks for built-in ribbon tabs controls
'----------------------------------------------------------

'--------------
' Button : btShowLocalizedStrings   (dev build only, Developer tab)
'--------------
'Callback for btShowLocalizedStrings onAction
Private Sub RCbShowLocalizedStrings(control As IRibbonControl)
    On Error GoTo ErrH:
    If Not ThisWorkbook.Maps.CloseUFormsBeforeLeaving Then Exit Sub 'the copy shown leaves the current sheet
    ThisWorkbook.Maps.MapsLocalizer.ShowLocalizedStringsForEditing
    DisplayMapeXlsmTab 'refreshes ribbon : the Finalize button appears
    Exit Sub
ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mmodCustomRibbon.RCbShowLocalizedStrings", Err.Description, Erl
End Sub

'Callback for btShowLocalizedStrings getEnabled
Private Sub RCbShowLocalizedStringsGetEnabled(control As IRibbonControl, ByRef returnedVal)
    returnedVal = False
    If ThisWorkbook.Maps Is Nothing Then Exit Sub
    '-- one editable copy at a time : ShowLocalizedStringsForEditing fails loud otherwise
    returnedVal = Not ThisWorkbook.Maps.MapsLocalizer.IsLocalizedStringsBeingEdited
End Sub

'Callback for btShowLocalizedStrings getVisible
Private Sub RCbShowLocalizedStringsGetVisible(control As IRibbonControl, ByRef returnedVal)
    returnedVal = False
    If ThisWorkbook.Maps Is Nothing Then Exit Sub
    returnedVal = ThisWorkbook.IsDevBuild
End Sub

'--------------
' ToggleButton : btToggleLibraries   (dev build only, Developer tab)
'--------------
'Callback for btToggleLibraries onAction
Private Sub RCbToggleLibraries(control As IRibbonControl, pressed As Boolean)
    On Error GoTo ErrH:
    If ThisWorkbook.Maps Is Nothing Then Exit Sub
    ThisWorkbook.Maps.MapsLibraries.LibrariesVisible = pressed
    Exit Sub
ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mmodCustomRibbon.RCbToggleLibraries", Err.Description, Erl
End Sub

'Callback for btToggleLibraries getPressed
Private Sub RCbToggleLibrariesGetPressed(control As IRibbonControl, ByRef returnedVal)
    returnedVal = False
    If ThisWorkbook.Maps Is Nothing Then Exit Sub
    returnedVal = ThisWorkbook.Maps.MapsLibraries.LibrariesVisible
End Sub

'Callback for btToggleLibraries getVisible
Private Sub RCbToggleLibrariesGetVisible(control As IRibbonControl, ByRef returnedVal)
    returnedVal = False
    If ThisWorkbook.Maps Is Nothing Then Exit Sub
    returnedVal = ThisWorkbook.IsDevBuild
End Sub

'--------------
' Button : btnDevDoc   (dev build only, Developer tab)
'--------------
'Callback for btnDevDoc getVisible
Private Sub RCbShowDevDocumentationGetVisible(control As IRibbonControl, ByRef returnedVal)
    returnedVal = False
    If ThisWorkbook.Maps Is Nothing Then Exit Sub
    returnedVal = ThisWorkbook.IsDevBuild
End Sub

'--------------
' ToggleButton : tgShapesEventsWatch   (dev build only, Developer tab)
'--------------
'----------------------------------------------------------
'-- Purpose       : Suspends the shapes watch so that map shapes can be handled by hand - nothing is locked
'-- Prerequisites : none
'-- Invoked       : ribbon (tgShapesEventsWatch onAction)
'-- Args          : pressed - True suspends, False resumes
'-- N.B           : the flag holds for the session, across maps (mxMapShapesEventsWatch>coCmdBrs_OnUpdate
'                   reads it at every tick) ; the suspension counter is never touched
'-- N.B           : releasing re-seeds the active map's watch : shapes may have been moved, added or
'                   deleted meanwhile. Any other map re-seeds at its own activation (StartWatching)
'----------------------------------------------------------
Private Sub RCbShapesEventsWatchOnAction(control As IRibbonControl, pressed As Boolean)
    On Error GoTo ErrH:
    mbUserWatchSuspended = pressed
    If pressed Then Exit Sub
    If ThisWorkbook.Maps Is Nothing Then Exit Sub
    If ThisWorkbook.Maps.ActiveMap Is Nothing Then Exit Sub
    With ThisWorkbook.Maps.ActiveMap.MapShapes.MapShapesEventsWatch
        .StopWatching
        .StartWatching ThisWorkbook.Maps.ActiveMap.MapSheet
    End With
    Exit Sub
ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mmodCustomRibbon.RCbShapesEventsWatchOnAction", Err.Description, Erl
End Sub

'Callback for tgShapesEventsWatch getPressed
Private Sub RCbShapesEventsWatchGetPressed(control As IRibbonControl, ByRef returnedVal)
    returnedVal = mbUserWatchSuspended
End Sub

'Callback for tgShapesEventsWatch getEnabled
Private Sub RCbShapesEventsWatchGetEnabled(control As IRibbonControl, ByRef returnedVal)
    returnedVal = False
    If msControlsEnabledTag = "0" Then Exit Sub
    If ThisWorkbook.Maps Is Nothing Then Exit Sub
    returnedVal = Not ThisWorkbook.Maps.ActiveMap Is Nothing
End Sub

'Callback for tgShapesEventsWatch getVisible
Private Sub RCbShapesEventsWatchGetVisible(control As IRibbonControl, ByRef returnedVal)
    returnedVal = False
    If ThisWorkbook.Maps Is Nothing Then Exit Sub
    returnedVal = ThisWorkbook.IsDevBuild
End Sub


'----------------------------------------------------------
' Callbacks and functions for commands
'----------------------------------------------------------

'Callback for PageSetupPageDialog onAction (repurposed command) : shows the built-in dialog, then
'detects the paper / orientation change when it closes
Private Sub RCbPageSetupDialog(control As IRibbonControl, ByRef cancelDefault)
    cancelDefault = True 'Replaces default command
    On Error Resume Next
    Application.Dialogs(xlDialogPageSetup).Show 'Shows page setup dialog
    On Error GoTo 0
    With ThisWorkbook.Maps
        If .ActiveMap Is Nothing Then Exit Sub
        If Not .MapsSheets.IsAMapSheet(ActiveSheet.CodeName) Then
            Exit Sub
        Else
            'Checks if page setup is available in add-in
            .ActiveMap.MapShapes.MapShapesEventsWatch.CheckPageSetupChange
        End If
    End With
End Sub



'----------------------------------------------------------
' Callbacks and functions for contextual tabs
'----------------------------------------------------------


'Callback for MyChartChangeTypeButton onAction
Private Sub RCbMyChartChangeTypeButtonOnAction(control As IRibbonControl)
    On Error GoTo ErrH:
    Dim oUForm          As Object
    Dim oParentShape    As Shape
    Dim exlChtType    As XlChartType
    Dim bDialogResult   As Boolean
    Application.ScreenUpdating = False
    With ThisWorkbook
'---- Sets variables
    If .Maps Is Nothing Then Set .Maps = New mxMaps
    exlChtType = ActiveChart.ChartType
    Set oParentShape = ActiveSheet.Shapes(ActiveChart.Parent.ShapeRange(1).Name)
'---- Refuses before the dialog while a chart of the type is hidden on the map. A map chart only :
'     any other chart gets the dialog as usual (mxDataShapes>ModifyDataShapesChartType asserts it)
    If .Maps.MapsSheets.IsAMapSheet(ActiveSheet.CodeName) Then
        If .Maps.ActiveMap.MapIDsHandler.IsShapeAMapObject(oParentShape.Name) Then
            If .Maps.ActiveMap.DataShapes.HasHiddenChartsOfType(oParentShape) Then
                MsgBox GetText("MBX_USRWARNG_MSG_TEXT_CHARTSHIDDENNOTYPECHANGE"), vbExclamation
                Application.ScreenUpdating = True
                Exit Sub
            End If
        End If
    End If
'---- Opens dialog box
    bDialogResult = Application.Dialogs(xlDialogChartType).Show
'---- Exits if 'Cancel' button was clicked in dialog box
    If Not bDialogResult Then Exit Sub
'---- Exits if chart handled is not a map chart or not on a map sheet
    If Not .Maps.MapsSheets.IsAMapSheet(ActiveSheet.CodeName) Then Exit Sub
    With .Maps.ActiveMap
        If Not .MapIDsHandler.IsShapeAMapObject(ActiveChart.Parent.ShapeRange(1).Name) Then Exit Sub
    '---- Closes uforms if opened
        For Each oUForm In VBA.UserForms
            Unload oUForm
        Next
    '---- Launches custom procedure
        If ActiveChart.ChartType <> exlChtType Then
            With .DataShapes
            If ThisWorkbook.Maps.MapsChartTypes.IsSupported(ActiveChart.ChartType) Then
                .ModifyDataShapesChartType ActiveChart.ChartType, oParentShape
            Else
                MsgBox GetText("RBN_CSTRIBBN_MSG_TEXT_CHARTTYPENOTSUPPORTED"), vbExclamation
                'Resets DataChartType to previous value
                .Item(ActiveChart.Parent.ShapeRange(1).Name).DataChart.ModifyChartType exlChtType
            End If
            End With
         End If
    End With '.Maps.ActiveMap
    End With 'ThisWorkbook
    Application.ScreenUpdating = True
    Exit Sub
ErrH:
    Application.ScreenUpdating = True
    fmodErrors_DisplayError Err.Number, Err.Source, "mmodCustomRibbon.RCbMyChartChangeTypeButtonOnAction", Err.Description, Erl
End Sub
'Callback for MyGroupChartType getLabel
Private Sub RCbMyGroupChartTypeGetLabel(control As IRibbonControl, ByRef returnedVal)
    returnedVal = GetText("RBN_CSTRIBBN_CTL_LBEL_CHARTCHANGETYPEGROUP")
End Sub
'Callback for MyChartChangeTypeButton getLabel
Private Sub RCbMyChartChangeTypeButtonGetLabel(control As IRibbonControl, ByRef returnedVal)
    returnedVal = GetText("RBN_CSTRIBBN_CTL_LBEL_CHARTCHANGETYPE")
End Sub
'Callback for MyChartChangeTypeButton getEnabled
Private Sub RCbMyChartChangeTypeButtonGetEnabled(control As IRibbonControl, ByRef returnedVal)
    returnedVal = True
End Sub
'Callback for MyChartEditDataSourceButton onAction
Private Sub RCbMyChartEditDataSourceButtonOnAction(control As IRibbonControl)
    On Error GoTo ErrH:
    '-- Excel's own dialog : the button is off on a map sheet
    Application.Dialogs(xlDialogChartSourceData).Show
    Exit Sub
ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mmodCustomRibbon.RCbMyChartEditDataSourceButtonOnAction", Err.Description, Erl
End Sub
'Callback for MyGroupChartData getLabel
Private Sub RCbMyGroupChartDataGetLabel(control As IRibbonControl, ByRef returnedVal)
    returnedVal = GetText("RBN_CSTRIBBN_CTL_LBEL_CHARTDATAGROUP")
End Sub
'Callback for MyChartEditDataSourceButton getLabel
Private Sub RCbMyChartEditDataSourceButtonGetLabel(control As IRibbonControl, ByRef returnedVal)
    returnedVal = GetText("RBN_CSTRIBBN_CTL_LBEL_CHARTEDITDATASOURCE")
End Sub
'Callback for MyChartEditDataSourceButton getEnabled
Private Sub RCbMyChartEditDataSourceButtonGetEnabled(control As IRibbonControl, ByRef returnedVal)
    returnedVal = Not ThisWorkbook.Maps.MapsSheets.IsAMapSheet(ActiveSheet.CodeName)
End Sub



'----------------------------------------------------------
' Functions for building selection dynamic menus and shapes selection
'----------------------------------------------------------

'----------------------------------------------------------
'-- Purpose       : Selects map shapes according to the ribbon dynamic-menu choice (by sector, by level,
'                   by type, the geocoded objects, the inland waters), offering to unhide the hidden ones
'-- Prerequisites : Me>Parent's Sectors and shape collections are loaded
'-- Invoked       : Me>SelectionBy
'-- Args          : oRibbonControl = the calling IRibbonControl (id and Tag carry the choice)
'----------------------------------------------------------
Public Sub SelectShapes(ByRef oRibbonControl As Object) 'IRibbonControl

    On Error GoTo ErrH:

Dim oSheet           As Worksheet
Dim mxActvMp         As mxMap
Dim mxSctShp         As mxSectorShape
Dim mxDShp           As Variant 'mxDataShape
Dim avSelection()
Dim vMapShape        As Variant
Dim sSectIDToMatch   As String
Dim sLevelToMatch    As String
Dim sDShpTypeToMatch As String
Dim iSelectCount     As Long
Dim i                As Long


    If ThisWorkbook.Maps.ActiveMap Is Nothing Then Exit Sub
    Set mxActvMp = ThisWorkbook.Maps.ActiveMap
    Set oSheet = mxActvMp.MapSheet


'---- Suspends shapes evnts watching
    mxActvMp.MapShapes.MapShapesEventsWatch.SuspendWatching


'---- Sets avSelection dimensions
    ReDim avSelection(1 To mxActvMp.SectorShapes.Count + mxActvMp.DataShapes.Count + _
                           mxActvMp.GeocodedShapes.Count + mxActvMp.BackgroundShapes.Count)

'---- Defines level to match and/or SectorParentedID to match according to selection type

    Select Case True

    '-- Selection by sector
    Case oRibbonControl.id Like msCTL_PRFIXS_CMDBTN_SLCTBYSECT & "*"
        With mxActvMp.MapIDsHandler
        If .IsGroupLevel(.GetLvlFromGroupedIDLength(oRibbonControl.Tag)) Then 'N.B: oRibbonControl.Tag = sector GroupedID
            sSectIDToMatch = .GetIDGroupID(oRibbonControl.Tag) 'GroupId of group selected in dynamic menu
            sLevelToMatch = .SetIDLevelID(peLevel0)
        Else
            sSectIDToMatch = .GetIDParentedIDFromGroupedID(oRibbonControl.Tag, .GetLvlFromGroupedIDLength(oRibbonControl.Tag)) 'ParentedID of sector selected in dynamic menu
            sLevelToMatch = mxActvMp.Sectors(sSectIDToMatch).Level
        End If
        End With
        
    '-- Selection by level
    Case oRibbonControl.id Like msCTL_PRFIXS_CMDBTN_SLCTBYLVEL & "*"
        sLevelToMatch = oRibbonControl.Tag
    
    '-- Selection by type
    Case oRibbonControl.id Like msCTL_PRFIXS_CMDBTN_SLCTBYTYPE_ALL & "*"
        'Nothing
    
    End Select
    
    
'---- Implements an array of shapes to select
    Select Case True

    '-- Shapes to select for a selection by DataShapeType
    Case oRibbonControl.id Like msCTL_PRFIXS_CMDBTN_SLCTBYTYPE_ALL & "*"
        sDShpTypeToMatch = oRibbonControl.Tag
        For Each vMapShape In mxActvMp.DataShapes
            If mxActvMp.MapIDsHandler.HasIDDataShapeTypeTokenID(vMapShape.DataShapeTypeTokenID, sDShpTypeToMatch) Then
                iSelectCount = iSelectCount + 1
                avSelection(iSelectCount) = vMapShape.ShapeUID
            End If
        Next
    '(array for a selection by DataShapeType)

   '-- Shapes to select for the geocoded objects : all of them
    Case oRibbonControl.id Like msCTL_PRFIXS_CMDBTN_SLCTGCODED & "*"
        For Each vMapShape In mxActvMp.GeocodedShapes
            iSelectCount = iSelectCount + 1
            avSelection(iSelectCount) = vMapShape.ShapeUID
        Next
    
    '-- Shapes to select for the inland waters : every lake and river
    Case oRibbonControl.id Like msCTL_PRFIXS_CMDBTN_SLCTWATERS & "*"
        For Each vMapShape In mxActvMp.BackgroundShapes
            If vMapShape.BgdType = peOBJ_MTYPES_BGSTYPE_LAKE Or vMapShape.BgdType = peOBJ_MTYPES_BGSTYPE_RIVER Then
                iSelectCount = iSelectCount + 1
                avSelection(iSelectCount) = vMapShape.ShapeUID
            End If
        Next
    
    '-- Shapes to select for a selection by Sector
    '- SectorShapes related to a sector (and DShapes if both)
    Case oRibbonControl.id Like msCTL_PRFIXS_CMDBTN_SLCTBYSECT_SSHP & "*" Or oRibbonControl.id Like msCTL_PRFIXS_CMDBTN_SLCTBYSECT_BOTH & "*"
        ' shapes of level passed in argument and all levels downwards
        If oRibbonControl.id Like msCTL_PRFIXS_CMDBTN_SLCTBYSECT_SSHPDOWN & "*" Or oRibbonControl.id Like msCTL_PRFIXS_CMDBTN_SLCTBYSECT_BOTHDOWN & "*" Then
            For Each mxSctShp In mxActvMp.SectorShapes
                If Val(mxSctShp.Level) >= Val(sLevelToMatch) And mxActvMp.MapIDsHandler.HasIDSectorParentedID(mxSctShp.ShapeUID, sSectIDToMatch) Then
                    iSelectCount = iSelectCount + 1
                    avSelection(iSelectCount) = mxSctShp.ShapeUID
                End If
            Next
            If oRibbonControl.id Like msCTL_PRFIXS_CMDBTN_SLCTBYSECT_BOTHDOWN & "*" Then
            For Each mxDShp In mxActvMp.DataShapes
                If Val(mxDShp.Level) >= Val(sLevelToMatch) And mxActvMp.MapIDsHandler.HasIDSectorParentedID(mxDShp.ShapeUID, sSectIDToMatch) Then
                    iSelectCount = iSelectCount + 1
                    avSelection(iSelectCount) = mxDShp.ShapeUID
                End If
            Next
            End If
        ' shapes of level passed in argument only
        Else
            For Each mxSctShp In mxActvMp.SectorShapes
                If mxSctShp.Level = sLevelToMatch And mxActvMp.MapIDsHandler.HasIDSectorParentedID(mxSctShp.ShapeUID, sSectIDToMatch) Then
                    iSelectCount = iSelectCount + 1
                    avSelection(iSelectCount) = mxSctShp.ShapeUID
                End If
            Next
            If oRibbonControl.id Like msCTL_PRFIXS_CMDBTN_SLCTBYSECT_BOTH & "*" Then
            For Each mxDShp In mxActvMp.DataShapes
                If mxDShp.Level = sLevelToMatch And mxActvMp.MapIDsHandler.HasIDSectorParentedID(mxDShp.ShapeUID, sSectIDToMatch) Then
                    iSelectCount = iSelectCount + 1
                    avSelection(iSelectCount) = mxDShp.ShapeUID
                End If
            Next
            End If
        End If
    '- DataShapes related to a sector
    Case oRibbonControl.id Like msCTL_PRFIXS_CMDBTN_SLCTBYSECT_DSHP & "*"
        ' shapes of level passed in argument and all level downwards
        If oRibbonControl.id Like msCTL_PRFIXS_CMDBTN_SLCTBYSECT_DSHPDOWN & "*" Then
            For Each mxDShp In mxActvMp.DataShapes
                If Val(mxDShp.Level) >= Val(sLevelToMatch) And mxActvMp.MapIDsHandler.HasIDSectorParentedID(mxDShp.ShapeUID, sSectIDToMatch) Then
                    iSelectCount = iSelectCount + 1
                    avSelection(iSelectCount) = mxDShp.ShapeUID
                End If
            Next
        ' shapes of level passed in argument only
        Else
            For Each mxDShp In mxActvMp.DataShapes
                If mxDShp.Level = sLevelToMatch And mxActvMp.MapIDsHandler.HasIDSectorParentedID(mxDShp.ShapeUID, sSectIDToMatch) Then
                    iSelectCount = iSelectCount + 1
                    avSelection(iSelectCount) = mxDShp.ShapeUID
                End If
            Next
        End If
    '(array for a selection by sector)
    
    '-- Shapes to select for a selection by Level
    '- SectorShapes of level passed in argument (and DShapes if both)
    Case oRibbonControl.id Like msCTL_PRFIXS_CMDBTN_SLCTBYLVEL_SSHP & "*" Or oRibbonControl.id Like msCTL_PRFIXS_CMDBTN_SLCTBYLVEL_BOTH & "*"
        ' shapes of level passed in argument and all level downwards
        If oRibbonControl.id Like msCTL_PRFIXS_CMDBTN_SLCTBYLVEL_SSHPDOWN & "*" Or oRibbonControl.id Like msCTL_PRFIXS_CMDBTN_SLCTBYLVEL_BOTHDOWN & "*" Then
            For Each mxSctShp In mxActvMp.SectorShapes
                If Val(mxSctShp.Level) >= Val(sLevelToMatch) Then
                    iSelectCount = iSelectCount + 1
                    avSelection(iSelectCount) = mxSctShp.ShapeUID
                End If
            Next
            If oRibbonControl.id Like msCTL_PRFIXS_CMDBTN_SLCTBYLVEL_BOTHDOWN & "*" Then
            For Each mxDShp In mxActvMp.DataShapes
                If Val(mxDShp.Level) >= Val(sLevelToMatch) Then
                    iSelectCount = iSelectCount + 1
                    avSelection(iSelectCount) = mxDShp.ShapeUID
                End If
            Next
            End If
        ' shapes of level passed in argument only
        Else
            For Each mxSctShp In mxActvMp.SectorShapes
                If mxSctShp.Level = sLevelToMatch Then
                    iSelectCount = iSelectCount + 1
                    avSelection(iSelectCount) = mxSctShp.ShapeUID
                End If
            Next
            If oRibbonControl.id Like msCTL_PRFIXS_CMDBTN_SLCTBYLVEL_BOTH & "*" Then
            For Each mxDShp In mxActvMp.DataShapes
                If Val(mxDShp.Level) >= Val(sLevelToMatch) Then
                    iSelectCount = iSelectCount + 1
                    avSelection(iSelectCount) = mxDShp.ShapeUID
                End If
            Next
            End If

        End If
    '- DataShapes of level passed in argument
    Case oRibbonControl.id Like msCTL_PRFIXS_CMDBTN_SLCTBYLVEL_DSHP & "*"
        ' shapes of level passed in argument and all level downwards
        If oRibbonControl.id Like msCTL_PRFIXS_CMDBTN_SLCTBYLVEL_DSHPDOWN & "*" Then
            For Each mxDShp In mxActvMp.DataShapes
                If Val(mxDShp.Level) >= Val(sLevelToMatch) Then
                    iSelectCount = iSelectCount + 1
                    avSelection(iSelectCount) = mxDShp.ShapeUID
                End If
            Next
        ' shapes of level passed in argument only
        Else
            For Each mxDShp In mxActvMp.DataShapes
                If mxDShp.Level = sLevelToMatch Then
                    iSelectCount = iSelectCount + 1
                    avSelection(iSelectCount) = mxDShp.ShapeUID
                End If
            Next
        End If
    End Select
    '(array for a selection by level)


'---- Shapes selection

    If iSelectCount = 0 Then

        MsgBox GetText("RBN_CSTRIBBN_MSG_TEXT_NOSHAPESELECTED"), vbInformation
        oSheet.Cells(1, 1).Select

    Else

        '-- one pass over the sheet : membership dictionary -> index arrays, and the visibility read in the
        '   same sweep. Shapes.Range(names) and Shapes(name) both scan the whole collection for each name
        Dim dctWanted As gpcDictionary
        Dim oShp As Shape
        Dim vLeftover As Variant
        Dim avIdxAll(), avIdxVis(), avIdxHid()
        Dim lIdx As Long, nAll As Long, nVis As Long, nHid As Long
        Dim bSelected As Boolean

        Set dctWanted = New gpcDictionary
        For i = 1 To iSelectCount
            dctWanted(avSelection(i)) = True
        Next
        ReDim avIdxAll(1 To dctWanted.Count): ReDim avIdxVis(1 To dctWanted.Count): ReDim avIdxHid(1 To dctWanted.Count)
        For Each oShp In oSheet.Shapes
            lIdx = lIdx + 1
            If dctWanted.Exists(oShp.Name) Then
                dctWanted.Remove oShp.Name
                nAll = nAll + 1: avIdxAll(nAll) = lIdx
                If oShp.Visible Then
                    nVis = nVis + 1: avIdxVis(nVis) = lIdx
                Else
                    nHid = nHid + 1: avIdxHid(nHid) = lIdx
                End If
            End If
        Next

        If nHid = 0 Then
            ReDim Preserve avIdxAll(1 To nAll)
            oSheet.Shapes.Range(avIdxAll).Select
            DoEvents    'forces the deferred adorner render to run now
            bSelected = True
        Else
            Select Case MsgBox(GetText("RBN_CSTRIBBN_MSG_TEXT_UNMASKFORSELECTION"), vbYesNoCancel + vbQuestion)
            Case vbYes
                For i = 1 To nHid
                    Set oShp = oSheet.Shapes(avIdxHid(i))   'index access : no scan
                    SetMapItemVisible mxActvMp, oShp, True  'the model's cache follows
                Next
                ReDim Preserve avIdxAll(1 To nAll)
                oSheet.Shapes.Range(avIdxAll).Select
                bSelected = True
            Case vbNo
                If nVis = 0 Then
                    MsgBox GetText("RBN_CSTRIBBN_MSG_TEXT_NOSHAPESELECTED"), vbInformation
                    oSheet.Cells(1, 1).Select
                Else
                    ReDim Preserve avIdxVis(1 To nVis)
                    oSheet.Shapes.Range(avIdxVis).Select
                    bSelected = True
                End If
            Case vbCancel
                MsgBox GetText("RBN_CSTRIBBN_MSG_TEXT_NOSELECTION"), vbInformation
                oSheet.Cells(1, 1).Select
            End Select
        End If

        '-- What is left in dctWanted was not found at sheet level : members nested inside
        '   groups (grouped sectors). Deep name resolution for those few, extending the selection
        If bSelected Then
            For Each vLeftover In dctWanted.Keys
                oSheet.Shapes(vLeftover).Select Replace:=False
            Next
        End If

    End If


'Resumes shapes events watching (a selection moves nothing : skip the geometry reseed)
    mxActvMp.MapShapes.MapShapesEventsWatch.ResumeWatching False


    Exit Sub

ErrH:
    Dim lErrN As Long, sErrSrc As String, sErrDesc As String, lErrLine As Long
    lErrN = Err.Number: sErrSrc = Err.Source: sErrDesc = Err.Description: lErrLine = Erl
    On Error Resume Next
    mxActvMp.MapShapes.MapShapesEventsWatch.ResumeWatching
    On Error GoTo 0
    fmodErrors_RaiseError lErrN, sErrSrc, "mmodCustomRibbon.SelectShapes", sErrDesc, lErrLine

End Sub

'----------------------------------------------------------
'-- Purpose       : Dynamically builds the XML for the SelectBySect dropdown menu.
'-- Prerequisites : an active map.
'-- Invoked       : Me>RCbDynMenuSelectBySect
'-- Args          : none
'-- Returns       : the menu XML string
'----------------------------------------------------------
Private Function SelectBySectXMLBuilder() As String

    On Error GoTo ErrH:

Dim avTmp()         As Variant
Dim asShapeIDLvl1(), asShapeIDLvl2(), asShapeIDLvl3(), asShapeIDLvl4()
Dim dctChildren     As gpcDictionary
Dim dctMenuLabels   As gpcDictionary
Dim mxSctr          As mxSector
Dim vId             As Variant
Dim sSpltr          As String, sParent As String
Dim sSectL1Id       As String, sSectL2Id As String, sSectL3Id As String, sSectL4Id As String
Dim incL1           As Long, incL2 As Long, incL3 As Long
Dim i               As Long, inc As Long
Dim lSectorsCount   As Long
Dim iShpsCountLvl1  As Long, iShpsCountLvl2 As Long, iShpsCountLvl3 As Long, iShpsCountLvl4 As Long

    sSpltr = ThisWorkbook.PROJECTFIELDSPLITTER

'---- one preparation pass : per-level arrays (presized, sorted on label), menu labels,
'     then the parent->children index that replaces every nested Like scan
    Set dctMenuLabels = New gpcDictionary

    With ThisWorkbook.Maps.ActiveMap
    lSectorsCount = .Sectors.Count
    ReDim asShapeIDLvl1(0 To lSectorsCount): ReDim asShapeIDLvl2(0 To lSectorsCount)
    ReDim asShapeIDLvl3(0 To lSectorsCount): ReDim asShapeIDLvl4(0 To lSectorsCount)
    For Each mxSctr In .Sectors
        With .MapIDsHandler
        dctMenuLabels(mxSctr.InstanceUID) = mxSctr.GetLabel & " " & "(" & mxSctr.GetLabel(peFCT_UFFRMT_LBLSETG_SHORTLBL) & ")"
        Select Case mxSctr.Level
            Case .SetIDLevelID(peLevel1)
                asShapeIDLvl1(iShpsCountLvl1) = mxSctr.GetLabel & sSpltr & mxSctr.InstanceUID
                iShpsCountLvl1 = iShpsCountLvl1 + 1
            Case .SetIDLevelID(peLevel2)
                asShapeIDLvl2(iShpsCountLvl2) = mxSctr.GetLabel & sSpltr & mxSctr.InstanceUID
                iShpsCountLvl2 = iShpsCountLvl2 + 1
            Case .SetIDLevelID(peLevel3)
                asShapeIDLvl3(iShpsCountLvl3) = mxSctr.GetLabel & sSpltr & mxSctr.InstanceUID
                iShpsCountLvl3 = iShpsCountLvl3 + 1
            Case .SetIDLevelID(peLevel4)
                asShapeIDLvl4(iShpsCountLvl4) = mxSctr.GetLabel & sSpltr & mxSctr.InstanceUID
                iShpsCountLvl4 = iShpsCountLvl4 + 1
        End Select
        End With
    Next
    End With

    '-- Trims to actual counts ; an untouched level stays unallocated (IsArrayEmpty contract)
    If iShpsCountLvl1 > 0 Then ReDim Preserve asShapeIDLvl1(0 To iShpsCountLvl1 - 1) Else Erase asShapeIDLvl1
    If iShpsCountLvl2 > 0 Then ReDim Preserve asShapeIDLvl2(0 To iShpsCountLvl2 - 1) Else Erase asShapeIDLvl2
    If iShpsCountLvl3 > 0 Then ReDim Preserve asShapeIDLvl3(0 To iShpsCountLvl3 - 1) Else Erase asShapeIDLvl3
    If iShpsCountLvl4 > 0 Then ReDim Preserve asShapeIDLvl4(0 To iShpsCountLvl4 - 1) Else Erase asShapeIDLvl4

    '-- Shapes ID alphabetical sorting on label
    If Not fmodArraysFunctions.IsArrayEmpty(asShapeIDLvl1) Then
        asShapeIDLvl1 = fmodArraysFunctions.Sort(asShapeIDLvl1, LBound(asShapeIDLvl1), UBound(asShapeIDLvl1))
        For i = LBound(asShapeIDLvl1) To UBound(asShapeIDLvl1)
            asShapeIDLvl1(i) = Split(asShapeIDLvl1(i), sSpltr)(1)
        Next
    End If
    If Not fmodArraysFunctions.IsArrayEmpty(asShapeIDLvl2) Then
        asShapeIDLvl2 = fmodArraysFunctions.Sort(asShapeIDLvl2, LBound(asShapeIDLvl2), UBound(asShapeIDLvl2))
        For i = LBound(asShapeIDLvl2) To UBound(asShapeIDLvl2)
            asShapeIDLvl2(i) = Split(asShapeIDLvl2(i), sSpltr)(1)
        Next
    End If
    If Not fmodArraysFunctions.IsArrayEmpty(asShapeIDLvl3) Then
        asShapeIDLvl3 = fmodArraysFunctions.Sort(asShapeIDLvl3, LBound(asShapeIDLvl3), UBound(asShapeIDLvl3))
        For i = LBound(asShapeIDLvl3) To UBound(asShapeIDLvl3)
            asShapeIDLvl3(i) = Split(asShapeIDLvl3(i), sSpltr)(1)
        Next
    End If
    If Not fmodArraysFunctions.IsArrayEmpty(asShapeIDLvl4) Then
        asShapeIDLvl4 = fmodArraysFunctions.Sort(asShapeIDLvl4, LBound(asShapeIDLvl4), UBound(asShapeIDLvl4))
        For i = LBound(asShapeIDLvl4) To UBound(asShapeIDLvl4)
            asShapeIDLvl4(i) = Split(asShapeIDLvl4(i), sSpltr)(1)
        Next
    End If

    '-- Parent->children index, keyed by the model's own parent (ParentSectorParentedID) : the SourceIDs have
    '   variable lengths, so an ID cannot be sliced. The buckets keep the per-level sorted order
    Set dctChildren = New gpcDictionary
    With ThisWorkbook.Maps.ActiveMap
    If Not fmodArraysFunctions.IsArrayEmpty(asShapeIDLvl2) Then
        For i = LBound(asShapeIDLvl2) To UBound(asShapeIDLvl2)
            sParent = .Sectors(asShapeIDLvl2(i)).ParentSectorParentedID
            If Not dctChildren.Exists(sParent) Then dctChildren.Add sParent, New Collection
            dctChildren(sParent).Add asShapeIDLvl2(i)
        Next
    End If
    If Not fmodArraysFunctions.IsArrayEmpty(asShapeIDLvl3) Then
        For i = LBound(asShapeIDLvl3) To UBound(asShapeIDLvl3)
            sParent = .Sectors(asShapeIDLvl3(i)).ParentSectorParentedID
            If Not dctChildren.Exists(sParent) Then dctChildren.Add sParent, New Collection
            dctChildren(sParent).Add asShapeIDLvl3(i)
        Next
    End If
    If Not fmodArraysFunctions.IsArrayEmpty(asShapeIDLvl4) Then
        For i = LBound(asShapeIDLvl4) To UBound(asShapeIDLvl4)
            sParent = .Sectors(asShapeIDLvl4(i)).ParentSectorParentedID
            If Not dctChildren.Exists(sParent) Then dctChildren.Add sParent, New Collection
            dctChildren(sParent).Add asShapeIDLvl4(i)
        Next
    End If
    End With

'---- Dynamic menu start-tag
    FragsInit 8 * lSectorsCount + 64
    AddFrag "<menu xmlns=""http://schemas.microsoft.com/office/2006/01/customui"">"

'---- Dynamic menu items

    'With groups (original tests kept verbatim : GroupedID semantics - only the string
    'building and the leaf-gallery cap changed)
    If Not ThisWorkbook.Maps.ActiveMap.SectorsGroups Is Nothing Then

        Dim mxSctGrp As mxSectorsGroup
        For Each mxSctGrp In ThisWorkbook.Maps.ActiveMap.SectorsGroups

        AddFrag OpenMenu(vbNullString, mxSctGrp.GroupID, mxSctGrp.GetLabel(peFCT_UFFRMT_LBLSETG_SHORTLBL))
            AddFrag AddGroupMenuButtons(vbNullString, mxSctGrp.GroupID)
            AddFrag AddSeparator(vbNullString)

            For incL1 = LBound(asShapeIDLvl1) To UBound(asShapeIDLvl1): sSectL1Id = ThisWorkbook.Maps.ActiveMap.Sectors(asShapeIDLvl1(incL1)).GroupedID
            If ThisWorkbook.Maps.ActiveMap.MapIDsHandler.HasIDPrefix(sSectL1Id, mxSctGrp.GroupID) Then

            AddFrag OpenMenu(vbNullString, sSectL1Id, ThisWorkbook.Maps.ActiveMap.Sectors(asShapeIDLvl1(incL1)).GetLabel)
                AddFrag AddLvlMenuButtons(vbNullString, sSectL1Id)
                AddFrag AddSeparator(vbNullString)

                If Not fmodArraysFunctions.IsArrayEmpty(asShapeIDLvl2) Then
                    If Not fmodArraysFunctions.IsArrayEmpty(asShapeIDLvl3) Then
                    For incL2 = LBound(asShapeIDLvl2) To UBound(asShapeIDLvl2): sSectL2Id = ThisWorkbook.Maps.ActiveMap.Sectors(asShapeIDLvl2(incL2)).GroupedID
                    If sSectL2Id Like sSectL1Id & "*" Then

                    AddFrag OpenMenu(vbNullString, sSectL2Id, dctMenuLabels(asShapeIDLvl2(incL2)))
                        AddFrag AddLvlMenuButtons(vbNullString, sSectL2Id)
                        AddFrag AddSeparator(vbNullString)

                        If Not fmodArraysFunctions.IsArrayEmpty(asShapeIDLvl3) Then
                            If Not fmodArraysFunctions.IsArrayEmpty(asShapeIDLvl4) Then
                            For incL3 = LBound(asShapeIDLvl3) To UBound(asShapeIDLvl3): sSectL3Id = ThisWorkbook.Maps.ActiveMap.Sectors(asShapeIDLvl3(incL3)).GroupedID
                            If sSectL3Id Like sSectL2Id & "*" Then

                            AddFrag OpenMenu(vbNullString, sSectL3Id, dctMenuLabels(asShapeIDLvl3(incL3)))
                                AddFrag AddLvlMenuButtons(vbNullString, sSectL3Id)
                                AddFrag AddSeparator(vbNullString)

                                If dctChildren.Exists(asShapeIDLvl3(incL3)) Then
                                    If dctChildren(asShapeIDLvl3(incL3)).Count > clMENU_LEAFGALLERY_MAX Then
                                        AddFrag MakeButton("btnSelDtl", GetText("RBN_CSTRIBBN_CTL_LBEL_SELECTIONDETAILED") _
                                                & " (" & dctChildren(asShapeIDLvl3(incL3)).Count & ")", sSectL3Id, "RCbSelectionDetailed")
                                    Else
                                        inc = 0
                                        For Each vId In dctChildren(asShapeIDLvl3(incL3))
                                            AddFrag AddLeafGallery(vbNullString, inc, dctMenuLabels(vId), ThisWorkbook.Maps.ActiveMap.Sectors(vId).GroupedID)
                                            inc = inc + 1
                                        Next vId
                                    End If
                                End If

                            AddFrag CloseMenu(vbNullString)
                            End If
                            Next incL3

                            Else
                            If dctChildren.Exists(asShapeIDLvl2(incL2)) Then
                                If dctChildren(asShapeIDLvl2(incL2)).Count > clMENU_LEAFGALLERY_MAX Then
                                    AddFrag MakeButton("btnSelDtl", GetText("RBN_CSTRIBBN_CTL_LBEL_SELECTIONDETAILED") _
                                            & " (" & dctChildren(asShapeIDLvl2(incL2)).Count & ")", sSectL2Id, "RCbSelectionDetailed")
                                Else
                                    inc = 0
                                    For Each vId In dctChildren(asShapeIDLvl2(incL2))
                                        AddFrag AddLeafGallery(vbNullString, inc, dctMenuLabels(vId), ThisWorkbook.Maps.ActiveMap.Sectors(vId).GroupedID)
                                        inc = inc + 1
                                    Next vId
                                End If
                            End If
                            End If

                        End If

                    AddFrag CloseMenu(vbNullString)
                    End If
                    Next incL2

                    Else
                    If dctChildren.Exists(asShapeIDLvl1(incL1)) Then
                        If dctChildren(asShapeIDLvl1(incL1)).Count > clMENU_LEAFGALLERY_MAX Then
                            AddFrag MakeButton("btnSelDtl", GetText("RBN_CSTRIBBN_CTL_LBEL_SELECTIONDETAILED") _
                                    & " (" & dctChildren(asShapeIDLvl1(incL1)).Count & ")", sSectL1Id, "RCbSelectionDetailed")
                        Else
                            inc = 0
                            For Each vId In dctChildren(asShapeIDLvl1(incL1))
                                AddFrag AddLeafGallery(vbNullString, inc, dctMenuLabels(vId), ThisWorkbook.Maps.ActiveMap.Sectors(vId).GroupedID)
                                inc = inc + 1
                            Next vId
                        End If
                    End If
                    End If

                End If

            AddFrag CloseMenu(vbNullString)
            End If
            Next incL1

        AddFrag CloseMenu(vbNullString)

        Next

    'Without groups : parent->children index, no nested scans
    Else

        For incL1 = LBound(asShapeIDLvl1) To UBound(asShapeIDLvl1): sSectL1Id = asShapeIDLvl1(incL1)

        AddFrag OpenMenu(vbNullString, sSectL1Id, dctMenuLabels(sSectL1Id))
            If fmodArraysFunctions.IsArrayEmpty(asShapeIDLvl2) Then
                AddFrag AddLeafButtons(vbNullString, sSectL1Id)
            Else
                AddFrag AddLvlMenuButtons(vbNullString, sSectL1Id)

                If Not fmodArraysFunctions.IsArrayEmpty(asShapeIDLvl3) Then
                    If dctChildren.Exists(sSectL1Id) Then
                    Dim vL2 As Variant, vL3 As Variant
                    For Each vL2 In dctChildren(sSectL1Id): sSectL2Id = CStr(vL2)

                    AddFrag OpenMenu(vbNullString, sSectL2Id, dctMenuLabels(sSectL2Id))
                        AddFrag AddLvlMenuButtons(vbNullString, sSectL2Id)

                        If Not fmodArraysFunctions.IsArrayEmpty(asShapeIDLvl4) Then
                            If dctChildren.Exists(sSectL2Id) Then
                            For Each vL3 In dctChildren(sSectL2Id): sSectL3Id = CStr(vL3)

                            AddFrag OpenMenu(vbNullString, sSectL3Id, dctMenuLabels(sSectL3Id))
                                AddFrag AddLvlMenuButtons(vbNullString, sSectL3Id)
                                AppendLeafGalleries sSectL3Id, dctChildren, dctMenuLabels
                            AddFrag CloseMenu(vbNullString)

                            Next vL3
                            End If
                        Else
                            AppendLeafGalleries sSectL2Id, dctChildren, dctMenuLabels
                        End If

                    AddFrag CloseMenu(vbNullString)
                    Next vL2
                    End If
                Else
                    AppendLeafGalleries sSectL1Id, dctChildren, dctMenuLabels
                End If

            End If

        AddFrag CloseMenu(vbNullString)
        Next incL1

    End If

'----Dynamic menu end-tag
    AddFrag CloseMenu(vbNullString)

    Dim sXml As String
    sXml = FragsJoin()

    #If mxDEBUG Then
    Dim oXmlProbe As Object, asLines() As String
    Set oXmlProbe = CreateObject("MSXML2.DOMDocument")
    If Not oXmlProbe.LoadXML(sXml) Then
        Debug.Print "SelectBySect XML INVALID : " & oXmlProbe.parseError.reason & _
                    " (line " & oXmlProbe.parseError.Line & ", col " & oXmlProbe.parseError.linepos & ")"
        Debug.Print "> " & oXmlProbe.parseError.srcText
    Else
        Debug.Print "SelectBySect XML well-formed (" & Len(sXml) & " chars) - if the menu still " & _
                    "shows nothing, an id/attribute breaks the ribbon SCHEMA (ids must be alphanumeric)"
    End If
    asLines = Split(sXml, vbCrLf)
    For i = LBound(asLines) To IIf(UBound(asLines) > 40, 40, UBound(asLines))
        Debug.Print asLines(i)
    Next i
    #End If

    SelectBySectXMLBuilder = sXml

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mmodCustomRibbon.SelectBySectXMLBuilder", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Dynamically builds the XML for the SelectByLvl dropdown menu.
'-- Prerequisites : an active map.
'-- Invoked       : Me>RCbDynMenuSelectByLvl
'-- Args          : none
'-- Returns       : the menu XML string
'----------------------------------------------------------
Private Function SelectByLvlXMLBuilder() As String

Dim avTmp() As Variant
Dim k        As Variant
Dim sTmp     As String
Dim i        As Long

'---- Sorted array of level ID / level label pairs
    i = 1
    ReDim avTmp(1 To ThisWorkbook.Maps.ActiveMap.MapLevels.Count, 0 To 1)
    For Each k In ThisWorkbook.Maps.ActiveMap.MapLevels.Keys
        avTmp(i, 0) = Val(k)
        avTmp(i, 1) = ThisWorkbook.Maps.ActiveMap.MapLevels(k)
        i = i + 1
    Next
    fmodArraysFunctions.SortWithColChoice avTmp, LBound(avTmp), UBound(avTmp), 0
    
'---- Dynamic menu start-tag
    sTmp = "<menu xmlns=""http://schemas.microsoft.com/office/2006/01/customui"">"

'---- Adds menu items
        For i = LBound(avTmp, 1) To UBound(avTmp, 1)
        sTmp = OpenMenu(sTmp, avTmp(i, 0), avTmp(i, 1))
            If avTmp(i, 0) = 0 Then
                sTmp = AddGroupMenuButtons(sTmp, avTmp(i, 0))
            ElseIf avTmp(i, 0) = ThisWorkbook.Maps.ActiveMap.GetMaxLevel() Then
                sTmp = AddLeafButtons(sTmp, avTmp(i, 0))
            Else
                sTmp = AddLvlMenuButtons(sTmp, avTmp(i, 0))
            End If
        sTmp = CloseMenu(sTmp)
        Next i
    
'---- Dynamic menu end-tag
    sTmp = CloseMenu(sTmp)
    
    SelectByLvlXMLBuilder = sTmp
    

End Function

'----------------------------------------------------------
'-- Purpose       : Dynamically builds the XML for the SelectByType dropdown menu.
'-- Prerequisites : an active map.
'-- Invoked       : Me>RCbDynMenuSelectByType
'-- Args          : none
'-- Returns       : the menu XML string
'-- N.B           : the geocoded objects and the inland waters (lakes and rivers drawn from the source)
'                   are no data shape type : each family gets its own button, after a separator, as
'                   soon as the map holds some
'----------------------------------------------------------
Private Function SelectByTypeXMLBuilder() As String
    
Dim mxActvMp        As mxMap
Dim mxDShpType      As mxDataShapeType
Dim mxDShpTypeToken As mxDataShapeTypeToken
Dim mxBgdShp        As mxBackgroundShape
Dim sTmp            As String
Dim bTypeButtons    As Boolean
Dim bWaterShapes    As Boolean

    Set mxActvMp = ThisWorkbook.Maps.ActiveMap

    'Dynamic menu start-tag
    sTmp = "<menu xmlns=""http://schemas.microsoft.com/office/2006/01/customui"">" & vbCrLf

    'adds menu items
    For Each mxDShpType In mxActvMp.DataShapeTypes
        For Each mxDShpTypeToken In mxDShpType.Tokens
            If (mxDShpTypeToken.MapObjectType = peContainerObjType) _
              Or (mxActvMp.MapIDsHandler.IsType(mxDShpTypeToken.TypeID, peSector, peLabel) _
                  And mxActvMp.AreSectorLabelsDrawn) _
              Or (mxActvMp.MapIDsHandler.IsType(mxDShpTypeToken.TypeID, peLabelShape, peLabel)) Then
                sTmp = sTmp & _
                "<button " & _
                CreateAttribute("id", msCTL_PRFIXS_CMDBTN_SLCTBYTYPE_ALL & _
                    Replace(mxDShpTypeToken.TokenID, msGEN_SPLITTER_UNDERSCORE, vbNullString)) & " " & _
                CreateAttribute("label", mxActvMp.MapIDsHandler.GetLabelFromSuffix(mxDShpType.DType, mxActvMp.Language)) & " " & _
                CreateAttribute("tag", mxDShpTypeToken.TokenID) & " " & _
                CreateAttribute("onAction", "SelectionBy") & _
                "/>" & vbCrLf
                bTypeButtons = True
            End If
        Next
    Next

    'geocoded objects : one button for all of them, labelled in the map language
    If mxActvMp.GeocodedShapes.Count > 0 Then
        If bTypeButtons Then sTmp = AddSeparator(sTmp) & vbCrLf
        sTmp = sTmp & _
        "<button " & _
        CreateAttribute("id", msCTL_PRFIXS_CMDBTN_SLCTGCODED) & " " & _
        CreateAttribute("label", ThisWorkbook.Maps.MapsLocalizer.GetText("PJT_DATATYPE_OBJ_LBEL_GCD", mxActvMp.Language)) & " " & _
        CreateAttribute("onAction", "SelectionBy") & _
        "/>" & vbCrLf
    End If

    'inland waters : one button for the lakes and rivers, labelled in the map language
    For Each mxBgdShp In mxActvMp.BackgroundShapes
        If mxBgdShp.BgdType = peOBJ_MTYPES_BGSTYPE_LAKE Or mxBgdShp.BgdType = peOBJ_MTYPES_BGSTYPE_RIVER Then
            bWaterShapes = True
            Exit For
        End If
    Next
    If bWaterShapes Then
        If bTypeButtons Or mxActvMp.GeocodedShapes.Count > 0 Then sTmp = AddSeparator(sTmp) & vbCrLf
        sTmp = sTmp & _
        "<button " & _
        CreateAttribute("id", msCTL_PRFIXS_CMDBTN_SLCTWATERS) & " " & _
        CreateAttribute("label", ThisWorkbook.Maps.MapsLocalizer.GetText("PJT_LAYERIDS_OBJ_LBEL_WATERSHAPES", mxActvMp.Language)) & " " & _
        CreateAttribute("onAction", "SelectionBy") & _
        "/>" & vbCrLf
    End If

    'Dynamic menu end-tag
    sTmp = CloseMenu(sTmp)

    SelectByTypeXMLBuilder = sTmp
    
End Function

'----------------------------------------------------------
'-- Purpose       : Wrapper for a <menu> open-tag.
'-- Prerequisites : none
'-- Invoked       : Me>SelectByLvlXMLBuilder, >SelectBySectXMLBuilder
'-- Args          : sMenuString - the menu XML built so far
'                   sIdTag      - the menu id / tag
'                   sLabel      - the menu label
'-- Returns       : the XML with the menu open-tag appended
'----------------------------------------------------------
Private Function OpenMenu(ByVal sMenuString As String, ByVal sIdTag As String, ByVal sLabel As String) As String

    '-- the ribbon schema refuses an empty label (ST_String, minLength 1) : Office then drops the whole
    '   dynamic menu withoutt a word, and the menu shows empty. Raised here, the item is named
    If Len(sLabel) = 0 Then _
        Err.Raise peERR_ERRHDL_CODENBR_UNEXPECTEDACTION, "mmodCustomRibbon.OpenMenu", _
                  "The menu '" & sIdTag & "' has no label"

    OpenMenu = sMenuString & vbCrLf & "<" & "menu" & " " & _
    CreateAttribute("id", EncodeRibbonId("menu" & sIdTag)) & " " & _
                    CreateAttribute("label", sLabel) & " " & _
                    CreateAttribute("tag", sIdTag) & _
                    ">"
End Function

'----------------------------------------------------------
'-- Purpose       : Wrapper for a </menu> end-tag.
'-- Prerequisites : none
'-- Invoked       : Me>SelectByLvlXMLBuilder, >SelectBySectXMLBuilder, >SelectByTypeXMLBuilder
'-- Args          : sTmp - the menu XML built so far
'-- Returns       : the XML with the menu end-tag appended
'----------------------------------------------------------
Private Function CloseMenu(ByVal sTmp As String) As String
    CloseMenu = sTmp & vbCrLf & "</" & "menu" & ">"
End Function

'----------------------------------------------------------
'-- Purpose       : Wrapper for adding a <menuSeparator> to the menu.
'-- Prerequisites : none
'-- Invoked       : Me>SelectBySectXMLBuilder, >SelectByTypeXMLBuilder
'-- Args          : sMenuString - the menu XML built so far
'-- Returns       : the XML with a separator appended
'----------------------------------------------------------
Private Function AddSeparator(ByVal sMenuString As String) As String
    miSeparatorInc = miSeparatorInc + 1
    AddSeparator = sMenuString & vbCrLf & "<" & "menuSeparator" & " " & CreateAttribute("id", "separator" & miSeparatorInc) & "/>"
End Function

'----------------------------------------------------------
'-- Purpose       : Adds a gallery (with its buttons) to the menu for a group.
'-- Prerequisites : none
'-- Invoked       : Me>AppendLeafGalleries, >SelectBySectXMLBuilder
'-- Args          : sMenuString  - the menu XML built so far
'                   iInc         - the gallery index
'                   sGallryLabel - the gallery label
'                   sIdTag       - the id / tag
'-- Returns       : the XML with the gallery appended
'----------------------------------------------------------
Private Function AddLeafGallery(ByVal sMenuString As String, ByVal iInc As Long, ByVal sGallryLabel As String, ByVal sIdTag As String) As String
    Dim sTmp As String
    sTmp = sMenuString & MakeGallery(EncodeRibbonId("btnGalry" & sIdTag & iInc), sGallryLabel, sIdTag)
    AddLeafGallery = AddLeafButtons(sTmp, sIdTag) & "</gallery>"
End Function

'----------------------------------------------------------
'-- Purpose       : Adds the group-level select buttons (by current selection option).
'-- Prerequisites : none
'-- Invoked       : Me>SelectByLvlXMLBuilder, >SelectBySectXMLBuilder
'-- Args          : sMenuString - the menu XML built so far
'                   sIdTag      - the id / tag
'-- Returns       : the XML with the buttons appended
'----------------------------------------------------------
Private Function AddGroupMenuButtons(ByVal sMenuString As String, ByVal sIdTag As String) As String
    Select Case miMenuSelectionOption
    Case meCTL_CSTMNU_BTNOPTN_SLCTBYLEVL
        AddGroupMenuButtons = sMenuString & _
         MakeButton(msCTL_PRFIXS_CMDBTN_SLCTBYLVEL_DSHP, GetText("RBN_CSTRIBBN_CTL_LBEL_SLCTBYLEVLDSHP"), sIdTag, "SelectionBy") & _
         MakeButton(msCTL_PRFIXS_CMDBTN_SLCTBYLVEL_SSHPDOWN, GetText("RBN_CSTRIBBN_CTL_LBEL_SLCTBYLEVLSSHPDOWN"), sIdTag, "SelectionBy") & _
         MakeButton(msCTL_PRFIXS_CMDBTN_SLCTBYLVEL_DSHPDOWN, GetText("RBN_CSTRIBBN_CTL_LBEL_SLCTBYLEVLDSHPDOWN"), sIdTag, "SelectionBy") & _
         MakeButton(msCTL_PRFIXS_CMDBTN_SLCTBYLVEL_BOTHDOWN, GetText("RBN_CSTRIBBN_CTL_LBEL_SLCTBYLEVLBOTHDOWN"), sIdTag, "SelectionBy")
    Case meCTL_CSTMNU_BTNOPTN_SLCTBYSECT
        AddGroupMenuButtons = sMenuString & _
         MakeButton(msCTL_PRFIXS_CMDBTN_SLCTBYSECT_DSHP, GetText("RBN_CSTRIBBN_CTL_LBEL_SLCTBYSECTDSHP"), sIdTag, "SelectionBy") & _
         MakeButton(msCTL_PRFIXS_CMDBTN_SLCTBYSECT_SSHPDOWN, GetText("RBN_CSTRIBBN_CTL_LBEL_SLCTBYSECTSSHPDOWN"), sIdTag, "SelectionBy") & _
         MakeButton(msCTL_PRFIXS_CMDBTN_SLCTBYSECT_DSHPDOWN, GetText("RBN_CSTRIBBN_CTL_LBEL_SLCTBYSECTDSHPDOWN"), sIdTag, "SelectionBy") & _
         MakeButton(msCTL_PRFIXS_CMDBTN_SLCTBYSECT_BOTHDOWN, GetText("RBN_CSTRIBBN_CTL_LBEL_SLCTBYSECTBOTHDOWN"), sIdTag, "SelectionBy")
    End Select
End Function

'----------------------------------------------------------
'-- Purpose       : Adds the level select buttons (by current selection option).
'-- Prerequisites : none
'-- Invoked       : Me>SelectByLvlXMLBuilder, >SelectBySectXMLBuilder
'-- Args          : sMenuString - the menu XML built so far
'                   sIdTag      - the id / tag
'-- Returns       : the XML with the buttons appended
'----------------------------------------------------------
Private Function AddLvlMenuButtons(ByVal sMenuString As String, ByVal sIdTag As String) As String
    Select Case miMenuSelectionOption
    Case meCTL_CSTMNU_BTNOPTN_SLCTBYLEVL
    AddLvlMenuButtons = sMenuString & _
        MakeButton(msCTL_PRFIXS_CMDBTN_SLCTBYLVEL_SSHP, GetText("RBN_CSTRIBBN_CTL_LBEL_SLCTBYLEVLSSHP"), sIdTag, "SelectionBy") & _
        MakeButton(msCTL_PRFIXS_CMDBTN_SLCTBYLVEL_DSHP, GetText("RBN_CSTRIBBN_CTL_LBEL_SLCTBYLEVLDSHP"), sIdTag, "SelectionBy") & _
        MakeButton(msCTL_PRFIXS_CMDBTN_SLCTBYLVEL_BOTH, GetText("RBN_CSTRIBBN_CTL_LBEL_SLCTBYLEVLBOTH"), sIdTag, "SelectionBy") & _
        MakeButton(msCTL_PRFIXS_CMDBTN_SLCTBYLVEL_SSHPDOWN, GetText("RBN_CSTRIBBN_CTL_LBEL_SLCTBYLEVLSSHPDOWN"), sIdTag, "SelectionBy") & _
        MakeButton(msCTL_PRFIXS_CMDBTN_SLCTBYLVEL_DSHPDOWN, GetText("RBN_CSTRIBBN_CTL_LBEL_SLCTBYLEVLDSHPDOWN"), sIdTag, "SelectionBy") & _
        MakeButton(msCTL_PRFIXS_CMDBTN_SLCTBYLVEL_BOTHDOWN, GetText("RBN_CSTRIBBN_CTL_LBEL_SLCTBYLEVLBOTHDOWN"), sIdTag, "SelectionBy")
    Case meCTL_CSTMNU_BTNOPTN_SLCTBYSECT
    AddLvlMenuButtons = sMenuString & _
        MakeButton(msCTL_PRFIXS_CMDBTN_SLCTBYSECT_SSHP, GetText("RBN_CSTRIBBN_CTL_LBEL_SLCTBYSECTSSHP"), sIdTag, "SelectionBy") & _
        MakeButton(msCTL_PRFIXS_CMDBTN_SLCTBYSECT_DSHP, GetText("RBN_CSTRIBBN_CTL_LBEL_SLCTBYSECTDSHP"), sIdTag, "SelectionBy") & _
        MakeButton(msCTL_PRFIXS_CMDBTN_SLCTBYSECT_BOTH, GetText("RBN_CSTRIBBN_CTL_LBEL_SLCTBYSECTBOTH"), sIdTag, "SelectionBy") & _
        MakeButton(msCTL_PRFIXS_CMDBTN_SLCTBYSECT_SSHPDOWN, GetText("RBN_CSTRIBBN_CTL_LBEL_SLCTBYSECTSSHPDOWN"), sIdTag, "SelectionBy") & _
        MakeButton(msCTL_PRFIXS_CMDBTN_SLCTBYSECT_DSHPDOWN, GetText("RBN_CSTRIBBN_CTL_LBEL_SLCTBYSECTDSHPDOWN"), sIdTag, "SelectionBy") & _
        MakeButton(msCTL_PRFIXS_CMDBTN_SLCTBYSECT_BOTHDOWN, GetText("RBN_CSTRIBBN_CTL_LBEL_SLCTBYSECTBOTHDOWN"), sIdTag, "SelectionBy")
    End Select
End Function

'----------------------------------------------------------
'-- Purpose       : Adds the leaf select buttons of the SelectBySect and SelectByLvl menus.
'-- Prerequisites : none
'-- Invoked       : Me>AddLeafGallery, >SelectByLvlXMLBuilder, >SelectBySectXMLBuilder
'-- Args          : sMenuString - the menu XML built so far
'                   sIdTag      - the id / tag
'-- Returns       : the XML with the buttons appended
'----------------------------------------------------------
Private Function AddLeafButtons(ByVal sMenuString As String, ByVal sIdTag As String) As String
    Select Case miMenuSelectionOption
    Case meCTL_CSTMNU_BTNOPTN_SLCTBYLEVL
        AddLeafButtons = sMenuString & _
         MakeButton(msCTL_PRFIXS_CMDBTN_SLCTBYLVEL_SSHP, GetText("RBN_CSTRIBBN_CTL_LBEL_SLCTBYLEVLSSHP"), sIdTag, "SelectionBy") & _
         MakeButton(msCTL_PRFIXS_CMDBTN_SLCTBYLVEL_DSHP, GetText("RBN_CSTRIBBN_CTL_LBEL_SLCTBYLEVLDSHP"), sIdTag, "SelectionBy") & _
         MakeButton(msCTL_PRFIXS_CMDBTN_SLCTBYLVEL_BOTH, GetText("RBN_CSTRIBBN_CTL_LBEL_SLCTBYLEVLBOTH"), sIdTag, "SelectionBy")
    Case meCTL_CSTMNU_BTNOPTN_SLCTBYSECT
    AddLeafButtons = sMenuString & _
         MakeButton(msCTL_PRFIXS_CMDBTN_SLCTBYSECT_SSHP, GetText("RBN_CSTRIBBN_CTL_LBEL_SLCTBYSECTSSHP"), sIdTag, "SelectionBy") & _
         MakeButton(msCTL_PRFIXS_CMDBTN_SLCTBYSECT_DSHP, GetText("RBN_CSTRIBBN_CTL_LBEL_SLCTBYSECTDSHP"), sIdTag, "SelectionBy") & _
         MakeButton(msCTL_PRFIXS_CMDBTN_SLCTBYSECT_BOTH, GetText("RBN_CSTRIBBN_CTL_LBEL_SLCTBYSECTBOTH"), sIdTag, "SelectionBy")
    End Select
End Function

'----------------------------------------------------------
'-- Purpose       : Wrapper for a <gallery> open-tag.
'-- Prerequisites : none
'-- Invoked       : Me>AddLeafGallery
'-- Args          : sID    - the gallery id
'                   sLabel - the gallery label
'                   sTag   - the tag
'-- Returns       : the gallery open-tag XML
'----------------------------------------------------------
Private Function MakeGallery(ByVal sID As String, ByVal sLabel As String, ByVal sTag As String) As String
    
    MakeGallery = vbCrLf & "<" & "gallery" & " " & _
                    CreateAttribute("id", sID) & " " & _
                    CreateAttribute("label", sLabel) & " " & _
                    CreateAttribute("tag", sTag) & _
                    ">"
End Function

'----------------------------------------------------------
'-- Purpose       : Wrapper for a <button> tag (id / label / tag / onAction).
'-- Prerequisites : none
'-- Invoked       : Me>AddGroupMenuButtons, >AddLeafButtons, >AddLvlMenuButtons,
'                   >AppendLeafGalleries, >SelectBySectXMLBuilder
'-- Args          : sPrefix - the button id prefix
'                   sLabel  - the button label
'                   sIdTag  - the id / tag
'                   sProcId - the onAction callback name
'-- Returns       : the button XML
'----------------------------------------------------------
Private Function MakeButton(ByVal sPrefix As String, ByVal sLabel As String, ByVal sIdTag As String, ByVal sProcId As String) As String

    MakeButton = vbCrLf & "<button " & _
                    CreateAttribute("id", EncodeRibbonId(sPrefix & sIdTag)) & " " & _
                    CreateAttribute("label", sLabel) & " " & _
                    CreateAttribute("tag", sIdTag) & " " & _
                    CreateAttribute("onAction", sProcId) & _
                    "/>"
End Function

'----------------------------------------------------------
'-- Purpose       : Generic constructor for a ribbon-XML attribute (name="value").
'-- Prerequisites : none
'-- Invoked       : Me>AddSeparator, >MakeButton, >MakeGallery, >OpenMenu, >SelectByTypeXMLBuilder
'-- Args          : sAttribut - the attribute name
'                   sData     - the attribute value
'-- Returns       : the attribute XML fragment
'----------------------------------------------------------
Private Function CreateAttribute(ByVal sAttribut As String, ByVal sData As String) As String
    '-- XML-escaped : one & < > or " in a value (a sector label, a folder path) made the ribbon reject
    '   the whole menu, silently. The ribbon hands the original value back to the callbacks
    sData = Replace(sData, "&", "&amp;")
    sData = Replace(sData, "<", "&lt;")
    sData = Replace(sData, ">", "&gt;")
    sData = Replace(sData, Chr(34), "&quot;")
    CreateAttribute = sAttribut & "=" & Chr(34) & sData & Chr(34)
End Function

'----------------------------------------------------------
'-- Purpose       : A valid ribbon control id from a raw one : letters and digits are kept, "Z" becomes
'                   "ZZ", any other character "Z" and its code on four hex digits ("$" -> "Z0024"). The
'                   ribbon schema silently rejects the whole menu XML on one invalid id (the '$' of padded
'                   SourceIDs emptied the BySect menu). TAGS are never encoded - the callbacks parse them
'-- Invoked       : Me>AddLeafGallery, >MakeButton, >OpenMenu
'-- Args          : sId - the raw id
'-- Returns       : the encoded id
'-- N.B           : one-to-one : two raw ids never give the same id. Dropping the characters did : the
'                   sector "$B" of the group "$A" and a group "AB" both gave "menuAB", and Office then
'                   drops the whole menu without a word
'----------------------------------------------------------
Private Function EncodeRibbonId(ByVal sID As String) As String
    Dim i As Long, sChar As String
    For i = 1 To Len(sID)
        sChar = Mid$(sID, i, 1)
        If sChar = "Z" Then
            EncodeRibbonId = EncodeRibbonId & "ZZ"
        ElseIf sChar Like "[0-9A-Za-z]" Then
            EncodeRibbonId = EncodeRibbonId & sChar
        Else
            EncodeRibbonId = EncodeRibbonId & "Z" & Right$("000" & Hex$(AscW(sChar)), 4)
        End If
    Next i
End Function

'----------------------------------------------------------
'-- Purpose       : Wrapper for ThisWorkbook.Maps.MapsLocalizer.GetText function
'-- Prerequisites : None
'-- Invoked       : Me (130 procedures)
'-- Args          : text ID
'-- Returns       : localized text
'----------------------------------------------------------
Private Function GetText(ByVal sText As String) As String
    If ThisWorkbook.AppEvtMngr Is Nothing Then
        Set ThisWorkbook.AppEvtMngr = New mxAppEventsManager
    End If
    If ThisWorkbook.Maps Is Nothing Then
        Set ThisWorkbook.Maps = New mxMaps
        ThisWorkbook.InitMapsLanguage
    End If
    GetText = ThisWorkbook.Maps.MapsLocalizer.GetText(sText)
End Function

'----------------------------------------------------------
'-- Purpose       : Initializes the fragment store of the dynamic-menu builders.
'-- Invoked       : Me>SelectBySectXMLBuilder
'-- Args          : lCapacity - initial slot count (grows by doubling)
'----------------------------------------------------------
Private Sub FragsInit(ByVal lCapacity As Long)
    ReDim masMenuFrags(0 To IIf(lCapacity < 64, 64, lCapacity))
    mlMenuFragCount = 0
End Sub

'----------------------------------------------------------
'-- Purpose       : Appends one XML fragment to the store.
'-- Invoked       : Me>AppendLeafGalleries, >SelectBySectXMLBuilder
'-- Args          : sFrag - the fragment
'----------------------------------------------------------
Private Sub AddFrag(ByVal sFrag As String)
    If mlMenuFragCount > UBound(masMenuFrags) Then ReDim Preserve masMenuFrags(0 To UBound(masMenuFrags) * 2)
    masMenuFrags(mlMenuFragCount) = sFrag
    mlMenuFragCount = mlMenuFragCount + 1
End Sub

'----------------------------------------------------------
'-- Purpose       : Joins the stored fragments into the final XML and releases the store.
'-- Invoked       : Me>SelectBySectXMLBuilder
'-- Returns       : the joined XML string
'----------------------------------------------------------
Private Function FragsJoin() As String
    If mlMenuFragCount = 0 Then Exit Function
    ReDim Preserve masMenuFrags(0 To mlMenuFragCount - 1)
    FragsJoin = Join(masMenuFrags, vbNullString)
    Erase masMenuFrags
End Function

'----------------------------------------------------------
'-- Purpose       : Appends the leaf galleries of one parent's children - or one
'                   "detailed selection" entry when their count exceeds the cap
'                   (a ribbon menu with thousands of leaves is unusable and costly).
'-- Invoked       : Me>SelectBySectXMLBuilder
'-- Args          : sParentId - the parent sector UID ; dctChildren / dctMenuLabels -
'                   the preparation-pass indexes
'----------------------------------------------------------
Private Sub AppendLeafGalleries(ByVal sParentId As String, ByVal dctChildren As gpcDictionary, ByVal dctMenuLabels As gpcDictionary)

    Dim vChild As Variant
    Dim i      As Long

    If Not dctChildren.Exists(sParentId) Then Exit Sub

    If dctChildren(sParentId).Count > clMENU_LEAFGALLERY_MAX Then
        AddFrag MakeButton("btnSelDtl", GetText("RBN_CSTRIBBN_CTL_LBEL_SELECTIONDETAILED") _
                           & " (" & dctChildren(sParentId).Count & ")", sParentId, "RCbSelectionDetailed")
    Else
        For Each vChild In dctChildren(sParentId)
            AddFrag AddLeafGallery(vbNullString, i, dctMenuLabels(vChild), CStr(vChild))
            i = i + 1
        Next vChild
    End If

End Sub

'Callback for the capped-menu "detailed selection" buttons onAction
Private Sub RCbSelectionDetailed(IRControl As IRibbonControl)
    On Error GoTo ErrH:
'-- placeholder : the detailed selection form does not exist yet. IRControl.Tag carries the UID of the
'   parent sector it is to open on
    MsgBox GetText("RBN_CSTRIBBN_MSG_TEXT_SELECTIONDETAILEDTODO"), vbInformation
    Exit Sub
ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "mmodCustomRibbon.RCbSelectionDetailed", Err.Description, Erl
End Sub



