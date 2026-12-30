VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "ThisWorkbook"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = True
'******************************************************************************
' MapeXlsm project - (c) B. Chevrier
' SPDX-License-Identifier: LicenseRef-MapeXlsm-1.1
' Licensed under the MapeXlsm License 1.1
' https://mapexlsm.fr/licence
' Third-party notices : see the NOTICE file
'******************************************************************************

'------------------------------------------------------------------------------
'
' Class name    : ThisWorkbook
' Purpose       : Handles add-in events
' Depends on    : mxAppEventsManager, mxMaps, mmodCustomRibbon
'
'------------------------------------------------------------------------------


'--------------------------------------
' Properties
'--------------------------------------
' Maps                                  mxMaps                              Read-Write  : project map model top class
' AppEvtMngr                            mxAppEventsManager                  Read-Write  : applicatino events handler
' IsDevBuild                            Boolean                             Read-Only   : True in the dev build (stamped by xdevBuildAddIn>StampBuild)
' ReleaseDate                           String                              Read-Only   : publication date of this release, ISO ; empty in the dev build (xdevBuildAddIn>StampBuild)
' IsSavable                             Boolean                             Read-Only   : is add-in savable (the dev build only)
' PROJECTSTRINGSPLITTER                 String                              Read-Only   : project default strings splitter
' PROJECTFIELDSPLITTER                  String                              Read-Only   : project default keys and arrays splitter
'--------------------------------------

'--------------------------------------
' Events (Class)
'--------------------------------------
' Workbook_AddinUninstall               ()                                              : Notes that the add-in is being unticked, for Workbook_BeforeClose
' Workbook_AfterSave                    (ByVal Success As Boolean)                      : Reports a successful save (dev trace)
' Workbook_BeforeClose                  (Cancel As Boolean)                             : Releases the events sink, protects the open maps when the add-in is unticked, tears the model down, forgets the ribbon pointer
' Workbook_BeforeSave                   (ByVal SaveAsUI As Boolean, Cancel As Boolean)  : Refuses any save outside the dev build (IsSavable), and says so
' Workbook_Open                         ()                                              : Initializes the app events manager and the add-in root class mxMaps
'--------------------------------------


Option Explicit

'----- Class properties variables
Private cpMaps                          As mxMaps
Private cpAppEvtMngr                    As mxAppEventsManager

'----- Class variables
Private ciIsDev                         As Integer      '0 = not probed yet (also after a VBA reset), 1 = user build, 2 = dev build
Private cbIsUninstalling                As Boolean      'the add-in was just unticked in the Add-ins dialog : its workbooks stay open without it

'----- Class constants
' custom-doc-property keys and build token ; MUST match the twins in xdevBuildAddIn
Private Const csVERSION_PROPERTY        As String = "MapeXlsmVersion"
Private Const csBUILD_PROPERTY          As String = "MapeXlsmBuild"
Private Const csBUILD_DEV               As String = "DEV"
Private Const csRELEASEDATE_PROPERTY    As String = "MapeXlsmReleaseDate"
' the public repository, for whoever wants to change the code
Private Const csREPOSITORY_URL          As String = "https://github.com/BenoitChevrier/MapeXlsm"


'----------------------------------------------------------
' Properties
'----------------------------------------------------------

''''''''''''''
' Maps
''''''''''''''
Public Property Get Maps() As mxMaps
    Set Maps = cpMaps
End Property

Public Property Set Maps(mxMps As mxMaps)
    Set cpMaps = mxMps
End Property

''''''''''''''
' AppEvtMngr
''''''''''''''
Public Property Get AppEvtMngr() As mxAppEventsManager
    Set AppEvtMngr = cpAppEvtMngr
End Property

Public Property Set AppEvtMngr(mxAppEvtMngr As mxAppEventsManager)
    Set cpAppEvtMngr = mxAppEvtMngr
End Property

''''''''''''''
' IsDevBuild
''''''''''''''
'-- N.B : read from the stamp, by a scan rather than an indexed read under Resume Next. An absent
'        stamp (a build older than it) reads as the User build : the safe side, it only refuses saves
Public Property Get IsDevBuild() As Boolean

Dim oProperty As Object

    For Each oProperty In ThisWorkbook.CustomDocumentProperties
        If oProperty.Name = csBUILD_PROPERTY Then
            IsDevBuild = (CStr(oProperty.Value) = csBUILD_DEV)
            Exit For
        End If
    Next oProperty

End Property

''''''''''''''
' ReleaseDate
''''''''''''''
'-- N.B : the publication date the User build stamps, ISO. Empty in the dev build and in a build
'        older than the stamp : mxMapsLicence>CoversThisRelease reads that as "covered"
Public Property Get ReleaseDate() As String

Dim oProperty As Object

    For Each oProperty In ThisWorkbook.CustomDocumentProperties
        If oProperty.Name = csRELEASEDATE_PROPERTY Then
            ReleaseDate = CStr(oProperty.Value)
            Exit For
        End If
    Next oProperty

End Property

''''''''''''''
' IsSavable
''''''''''''''
Public Property Get IsSavable() As Boolean
    IsSavable = Me.IsDevBuild
End Property

''''''''''''''
' PROJECTSTRINGSPLITTER
''''''''''''''
Public Property Get PROJECTSTRINGSPLITTER() As String
    PROJECTSTRINGSPLITTER = "_"
End Property

''''''''''''''
' PROJECTFIELDSPLITTER
''''''''''''''
Public Property Get PROJECTFIELDSPLITTER() As String
    PROJECTFIELDSPLITTER = "|"
End Property

''''''''''''''
' PROJECTFIELDSPLITTER
''''''''''''''
Public Property Get PROJECTPAIRSPLITTER() As String
    PROJECTPAIRSPLITTER = "="
End Property

'----------------------------------------------------------
' Events
'----------------------------------------------------------

'----------------------------------------------------------
'-- Purpose       : Checks access to the VBA project object model
'-- Prerequisites : None
'-- Invoked       : At workbook opening
'-- Args          : None
'----------------------------------------------------------
Private Sub Workbook_Open()

    On Error GoTo ErrH:

Dim sRunning As String

    '-- one MapeXlsm per Excel, the first opened wins : a second one (a dev build opened by hand next
    '   to the installed one) closes itself before building anything - no model, no events sink
    sRunning = OtherRunningInstance()
    If Len(sRunning) > 0 Then
        RefuseSecondInstance sRunning
        Exit Sub
    End If

    CheckTrustAccess

    Debug.Print ">> ThisWorkbook.Workbook_Open"
    Debug.Print " |--> Initializing application events manager"
    Set cpAppEvtMngr = New mxAppEventsManager

    Debug.Print " |--> Initializing add-in root class mxMaps"
    Set cpMaps = New mxMaps

    InitMapsLanguage

    '-- after the language : the message is localized. Warns, never blocks
    Me.Maps.MapsInstallation.CheckAtStartup

    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "ThisWorkbook.Workbook_Open", Err.Description, Erl

End Sub

Private Sub Workbook_BeforeClose(Cancel As Boolean)

    If Not Me.Maps Is Nothing Then
        Me.Maps.MapsTranslationAuthoring.GuardTranslationMatrixOnClose Me, Cancel
        '-- the user cancelled the close : leave the model standing, or the add-in would be dead while Excel stays open (mxAppEventsManager does the same)
        If Cancel Then
            cbIsUninstalling = False
            Exit Sub
        End If
    End If

    '-- the close is now certain. The application events sink goes FIRST : WithEvents keeps it hooked
    '   to Application, and an event reaching it during the teardown - or after it, Maps being Nothing -
    '   would run the handlers against a model being destroyed
    Set cpAppEvtMngr = Nothing

    If Not Me.Maps Is Nothing Then
        '-- the workbooks stay open without the add-in, and nothing will protect their maps any more. Not when
        '   Excel quits : they are closed one by one, each through its own close event
        If cbIsUninstalling Then Me.Maps.ProtectOpenWorkbooks
        Me.Maps.ShutDown
        Set Me.Maps = Nothing
    End If

    '-- out of the Maps guard : after a VBA reset, Maps is Nothing and the pointer must be forgotten all the same
    RibbonPointerForget

    '-- the User build : Excel would offer to save a changed code, which Workbook_BeforeSave refuses ; and answering
    '   Cancel would keep Excel open on an add-in already torn down
    If Not Me.IsSavable Then Me.Saved = True

End Sub

Private Sub Workbook_BeforeSave(ByVal SaveAsUI As Boolean, Cancel As Boolean)

    On Error GoTo ErrH:

    '-- the User build is never saved (no state in the add-in)
    If Me.IsSavable Then Exit Sub
    Cancel = True
    ExplainRefusedSave

    Exit Sub

ErrH:
    fmodErrors_DisplayError Err.Number, Err.Source, "ThisWorkbook.Workbook_BeforeSave", Err.Description, Erl

End Sub

Private Sub Workbook_AfterSave(ByVal Success As Boolean)
    If ThisWorkbook.Saved Then Debug.Print "Add-in saved !"
End Sub

Private Sub Workbook_AddinInstall()
'Debug.Print "add-in install"
End Sub

'-- the add-in is unticked in the Add-ins dialog. Only noted here : Workbook_BeforeClose follows and does the work,
'   once the close can no longer be cancelled
Private Sub Workbook_AddinUninstall()
    cbIsUninstalling = True
End Sub


'----------------------------------------------------------
'-- Purpose       : Dev-only : in the dev build (not the user build), warns if VBA-project access is not
'                   trusted - the dev tools (documentation, build) need it.
'                   Silent in the User build.
'-- Prerequisites : "Trust access to the VBA project object model" (Trust Center).
'-- Invoked       : Me>Workbook_Open
'----------------------------------------------------------
Private Sub CheckTrustAccess()

Dim bTrusted As Boolean
Dim lCount As Long

    If Not Me.IsDevBuild Then Exit Sub

    On Error Resume Next
    lCount = ThisWorkbook.VBProject.VBComponents.Count             ' raises if access not trusted
    bTrusted = (Err.Number = 0)
    On Error GoTo 0

    If Not bTrusted Then _
        MsgBox "Dev build : enable 'Trust access to the VBA project object model' " & _
               "(File > Options > Trust Center > Trust Center Settings > Macro Settings) " & _
               "so the dev tools (documentation, build) work.", vbExclamation, "MapeXlsm (dev)"

End Sub

'----------------------------------------------------------
'-- Purpose       : The full name of another MapeXlsm already open in this Excel, if any
'-- Prerequisites : none - runs before the model exists
'-- Invoked       : Me>Workbook_Open
'-- Returns       : that add-in's full name ; "" when this one is alone
'-- N.B           : nothing is stored, what is open is looked at - no state to release, nothing a
'                   VBA reset can leave stale. AddIns2 also lists the add-ins opened by hand, which
'                   AddIns does not ; an open one resolves by Workbooks(name), a closed one or an XLL
'                   does not, so the resolution alone says "open workbook". A MapeXlsm is recognized
'                   by BuildAddin's version stamp. Pure object model, no Win32 : meant to hold on Mac
'                   too (not measured there). The first opened wins : when it runs its
'                   Workbook_Open, it is alone
'----------------------------------------------------------
Private Function OtherRunningInstance() As String

    On Error GoTo ErrH:

Dim oAddIn As AddIn
Dim oWorkbook As Workbook
Dim oProperty As Object

    For Each oAddIn In Application.AddIns2
        Set oWorkbook = Nothing
        On Error Resume Next
        Set oWorkbook = Application.Workbooks(oAddIn.Name)
        On Error GoTo ErrH:
        If Not oWorkbook Is Nothing Then
            If Not oWorkbook Is ThisWorkbook Then
                For Each oProperty In oWorkbook.CustomDocumentProperties
                    If oProperty.Name = csVERSION_PROPERTY Then
                        OtherRunningInstance = oWorkbook.FullName
                        Exit Function
                    End If
                Next oProperty
            End If
        End If
    Next oAddIn

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "ThisWorkbook.OtherRunningInstance", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Tells the user that this build is not saved, and where to start from to change the code
'-- Prerequisites : None
'-- Invoked       : Me>Workbook_BeforeSave
'-- N.B           : changing the code may have reset the project : Maps is then Nothing, and the message brings
'                   its own localizer, in the language of Excel
'----------------------------------------------------------
Private Sub ExplainRefusedSave()

    On Error GoTo ErrH:

Dim oLocalizer As mxMapsLocalizer

    If Me.Maps Is Nothing Then
        Set oLocalizer = New mxMapsLocalizer
        oLocalizer.Language = InterfaceLanguage(oLocalizer, "")
    Else
        Set oLocalizer = Me.Maps.MapsLocalizer
    End If

    MsgBox oLocalizer.GetText("MBX_USRWARNG_MSG_TEXT_SAVEREFUSED") & vbCrLf & csREPOSITORY_URL, _
           vbInformation, oLocalizer.GetText("MBX_USRWARNG_MSG_TITL_SAVEREFUSED")

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "ThisWorkbook.ExplainRefusedSave", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Tells the user another MapeXlsm already runs in this Excel, then closes this one
'-- Prerequisites : nothing initialized - called before the model exists
'-- Invoked       : Me>Workbook_Open
'-- Args          : sRunning - the full name of the MapeXlsm already running
'-- N.B           : no model yet, so the message goes through a standalone localizer (its
'                   Class_Initialize reads Localized_Strings from ThisWorkbook, never Maps), in the
'                   OS interface language : the user's choice lives in the user library, which
'                   only the model reads
'----------------------------------------------------------
Private Sub RefuseSecondInstance(ByVal sRunning As String)

    On Error GoTo ErrH:

Dim oLocalizer As mxMapsLocalizer

    Set oLocalizer = New mxMapsLocalizer
    oLocalizer.Language = InterfaceLanguage(oLocalizer, "")

    MsgBox oLocalizer.GetText("MBX_USRWARNG_MSG_TEXT_SECONDINSTANCE") & vbCrLf & sRunning & vbCrLf & vbCrLf & _
           oLocalizer.GetText("MBX_USRWARNG_MSG_TEXT_SECONDINSTANCECLOSED") & vbCrLf & ThisWorkbook.FullName & vbCrLf & vbCrLf & _
           oLocalizer.GetText("MBX_USRWARNG_MSG_TEXT_SECONDINSTANCEHOWTO"), _
           vbExclamation, oLocalizer.GetText("MBX_USRWARNG_MSG_TITL_SECONDINSTANCE")
    Set oLocalizer = Nothing

    ThisWorkbook.Close SaveChanges:=False

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "ThisWorkbook.RefuseSecondInstance", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : The running add-in's version (stamped by BuildAddin)
'                   Doubles as the smoke-test compile marker
'----------------------------------------------------------
Public Function MapeXlsmVersion() As String
    On Error Resume Next
    MapeXlsmVersion = CStr(ThisWorkbook.CustomDocumentProperties(csVERSION_PROPERTY).Value)
    On Error GoTo 0
End Function

'----------------------------------------------------------
'-- Purpose       : Initializes Maps>MapsLocalizer>Language and >LocalizedStringsTable at add-in opening
'----------------------------------------------------------
Public Sub InitMapsLanguage()
    Me.Maps.MapsLocalizer.Language = InterfaceLanguage(Me.Maps.MapsLocalizer, _
        Me.Maps.MapsLibraries.ReadUserSetting(peOBJ_MXTPES_LIBSTNG_LANGUAGEID))
End Sub

'----------------------------------------------------------
'-- Purpose       : The interface language to use : the user's choice, else the OS interface
'                   language, else English when the localized strings table does not hold it
'-- Invoked       : Me>InitMapsLanguage, >RefuseSecondInstance
'-- Args          : oLocalizer - the localizer whose table decides ; sLanguageKey - the user's
'                   choice, "" when none
'----------------------------------------------------------
Private Function InterfaceLanguage(ByVal oLocalizer As mxMapsLocalizer, ByVal sLanguageKey As String) As String

    If sLanguageKey = "" Then
        On Error Resume Next
        sLanguageKey = CStr(Application.LanguageSettings.LanguageID(msoLanguageIDUI))
        On Error GoTo 0
    End If
    If Not oLocalizer.LocalizedStringsTable.ContainsList(sLanguageKey) Then sLanguageKey = "1033" 'N.B. : English is default language
    InterfaceLanguage = sLanguageKey

End Function













































