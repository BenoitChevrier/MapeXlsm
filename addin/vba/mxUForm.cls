VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "mxUForm"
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
' Class name    :   mxUForm
' Hierarchy     :   ThisWorkbook > mxMaps > mxMap > mxUForms > mxUForm
' Purpose       :   Wrapper for a single UserForm : owns its control state
'                   (ControlsTable, LoadedPages/Controls), its per-form event
'                   handler + bridge companions, and the control copy/reload logic.
' Depends on    :   mxUForms, mxMap, mxMapIDsHandler, gpcTable, gpcDictionary,
'                   mxDataShapeType, mxDataShapeTypeToken, mxUfCtrlEventsDispatcher,
'                   mxUfCtrlEventsHandlerI, mxUfCtrlEventsBridge, mxUfCtrlEventsHFormatting2,
'                   mxUfCtrlEventsHDataChoice, mxUfCtrlEventsHGrpsModification, mxUfCtrlEventsHGrpsAssignment,
'                   mxUfCtrlEventsHShapesVisibility, mxUfCtrlEventsHReloadShpAttribs
'------------------------------------------------------------------------------


'--------------------------------------
' Enumerations
'--------------------------------------
' Public  Enum peCTL_CLSTBX_COLINDXS                                                    : project listboxes columns indexes
' Private Enum ceTBL_LSKEYS_UFCTROLS_BACKUP                                             : controls table backup keys
'--------------------------------------

'--------------------------------------
' Properties
'--------------------------------------
' Parent                                mxUForms                            Read-Write  : write-once ; owning collection
' ParentMap                             mxMap                               Read-Write  : also wires MapIDsHandler
' MapIDsHandler                         mxMapIDsHandler                     Read-Only   : set through ParentMap
'
' UserForm                              Object                              Read-Write  : the wrapped MSForms UserForm ; Set instantiates the companions
' UserFormType                          String                              Read-Only   : TypeName of the wrapped form
' UserFormMxControls                    Collection                          Read-Write  : form controls wrapped as event dispatchers
' Name                                  String                              Read-Only   : = UserFormType
'
' ControlMaxDepthLevel                  Integer                             Read-Write  : scratch : deepest control nesting level (GetLevel)
'
' DataCounter                           Integer                             Read-Write  : running counter for new data sources
'
' LoadedPages                           gpcDictionary                       Read-Write  : pages already loaded (name -> is-dynamic flag)
' LoadedControls                        gpcDictionary                       Read-Write  : controls already reloaded (name -> True)
' ControlsTable                         gpcTable                            Read-Write  : persisted control state (value / visible / enabled / parent)
' PreviousPageName                      String                              Read-Write  : last active page (event bookkeeping)
' PreviousMultipageName                 String                              Read-Write  : last active multipage (event bookkeeping)
'
' UnloadCreatingNewDataSource           Boolean                             Read-Write  : unload guard : a new data source is being created
'
' EventsEnabled                         Boolean                             Read-Write  : master switch for control-event handling
'
' LoadingInProgress                     Boolean                             Read-Write  : suppresses table updates during (re)loading
'
' CallerControl                         Object                              Read-Write  : control that opened a child dialog (round-trip)
' CallerControlParentMxUForm            Object                              Read-Write  : the caller control's owning mxUForm
'
' ListBoxFrom                           Object                              Read-Write  : drag-drop source listbox
' ListBoxTo                             Object                              Read-Write  : drag-drop target listbox
' IndexFrom                             Long                                Read-Write  : drag-drop source index
' IndexTo                               Long                                Read-Write  : drag-drop target index
' PreviousText                          String                              Read-Write  : textbox value before edit (validation rollback)
' ListBoxFromList                       Variant()                           Read-Write  : snapshot of the source listbox items
'
' PreviousValue                         Variant                             Read-Write  : control value before change (rollback)
'
' CtrlEventsHandler                     mxUfCtrlEventsHandlerI              Read-Only   : per-form action handler (lazily instantiated)
' CtrlEventsBridge                      mxUfCtrlEventsBridge                Read-Only   : pseudo-events bridge companion
'
' SuppressControlEvents                 Boolean                             Read-Write  : while True, the control events are ignored
' ControlCancel                         Boolean                             Read-Write  : propagates ByRef Cancel through HandleControlEvent (Bridge/Binder)
' ControlEffect                         Long                                Read-Write  : propagates ByRef Effect through HandleControlEvent (Bridge/Binder)
' HasPendingReloads                     Boolean                             Read-Only   : deferred page reloads remain
'--------------------------------------

'--------------------------------------
' Methods
'--------------------------------------
'
' Public  CopyControls                  (ByRef oAllUfControls As Object, _
'                                        ByRef oSourceContainer As Object, _
'                                        ByRef oTargetControlsRoot As Object, _
'                                        ByVal sTargetDataShapeTypeTokenID As String, _
'                                        Optional ByVal sTargetLevel As Variant)        : deep-copies controls from a source container to a target (clones template pages)
' Private GetLevel                      (ByRef oCtrl As control)                        : computes a control's nesting depth (into ControlMaxDepthLevel)
'
' Public  PopulateControlsTable         (Optional ByRef oContainer As control)          : snapshots all controls' state into ControlsTable
' Public  UpdateControlsTable           (ByRef oCtrl As MSForms.control)                : refreshes one control's row in ControlsTable
' Private SaveControlProperties         (ByRef oCtrl As control, bNewControl As Boolean): writes one control's value/visible/enabled to ControlsTable
' Public  CopyControlValue              (ByVal sSourceName As String, _
'                                        ByVal sTargetName As String)                   : gives a control another one's value, on the form and in ControlsTable
' Public  GetLiveControl                (ByVal sControlName As String) As Object        : a control if it is on the form
' Public  ReloadPageControlsProperties  (ByRef oContainerPage As control)               : restores control state for a page (builds dynamic pages on demand)
' Private ReloadControlProperties       (ByRef oCtrl As control)                        : restores one control's saved state
' Public  ReloadControlValue            (ByVal sControlID As String) As Variant         : reads a control's saved value from ControlsTable
' Public  ReloadControlValue            (ByVal sControlID As String) As Variant         : reads a control's saved value from ControlsTable
' Public  SetObjectsMultipageStartPage  (ByVal oObjectsMltpg As MSForms.MultiPage)      : an objects multipage's pages and start page, from ControlsTable
'
' Public  MarkPageReloadPending         (ByVal sPageName As String)                     : marks one top-level page whose Activate reload is deferred (lazy)
' Public  ReloadAllPendingPages         (ByRef oTopLvlMltpg As MSForms.MultiPage)       : pays every still-deferred page reload, through the same proven ReloadPageControlsProperties
' Public  RegisterControlsAsMxControl   (cTargetCollection As Collection)               : wraps every form control as an event dispatcher
' Public  RegisterControlAsMxControl    (cTargetCollection As Collection, _
'                                        oTargetControl As control)                     : wraps one control as an event dispatcher (enables event watching)
' Private InstantiateUfCompanions       ()                                              : creates the per-form event handler + bridge
' Public  ReleaseUForm                  ()                                              : breaks the cycles the UForm is part of, so that it dies with its collection
' Public  ReleaseUFormGraph             () As Boolean                                   : full teardown of the UForm graph
' Public  ReleaseControls               ()                                              : drops every MSForms reference the UForm graph holds, while the controls are still alive
' Public  ShapeZOrder                   (ByVal sInstanceUID As String) As Long          : session cache of the shapes Z order
' Private BuildZOrderSnapshot           ()                                              : (Re)builds the Z-order snapshot in one pass
' Public  InvalidateZOrderSnapshot      ()                                              : drops the Z-order snapshot (rebuilt at next read)
'--------------------------------------


Option Explicit


'---- Class properties variables
Private cpParent                        As mxUForms
Private cpParentMap                     As mxMap
Private cpMapIDsHandler                 As mxMapIDsHandler

Private cpUserForm                      As Object
Private cpUserFormType                  As String
Private cpUserFormControls              As Collection
Private cpName                          As String

Private cpEventsEnabled                 As Boolean

Private cpLoadingInProgress             As Boolean
Private cpControlsTable                 As gpcTable

Private cpControlMaxDepthLevel          As Integer

Private cpDataCounter                   As Integer

Private cpLoadedPages                   As gpcDictionary
Private cpLoadedControls                As gpcDictionary
Private cpPendingReloadPages            As gpcDictionary
Private cpZOrderSnapshot                As gpcDictionary

Private cpPreviousPageName              As String
Private cpPreviousMultipageName         As String
Private cpUnloadCreatingNewDataSource   As Boolean

Private cpCallerControl                 As Object 'MSForms.Control
Private cpCallerControlParentMxUForm    As Object 'mxUform

Private cpListBoxFrom                   As Object 'MSForms.ListBox
Private cpListBoxTo                     As Object 'MSForms.ListBox
Private cpIndexFrom                     As Long
Private cpIndexTo                       As Long
Private cpPreviousText                  As String
Private cpListBoxFromList()

Private cpPreviousValue                 As Variant

Private cpCtrlEventsHandler             As mxUfCtrlEventsHandlerI 'Per-userform action handler (instantiated lazily in InstantiateCtrlEventsHandler)
Private cpCtrlEventsBridge              As mxUfCtrlEventsBridge

Private cpControlCancel                 As Boolean
Private cpControlEffect                 As Long

Private cbAreControlsReleased           As Boolean

Private cpSuppressControlEvents         As Boolean

'----- Class enumerations
Private Enum ceTBL_LSKEYS_UFCTROLS_BACKUP 'N.B: enum is 1-based as lists keys indexes in a gpcTable are 1-based
    cePARENTCONTROLNAME = 1
    ceCONTROLVALUE
    ceCONTROLVISIBLE
    ceCONTROLENABLED
End Enum


'----------------------------------------------------------
' Public enumerations
'----------------------------------------------------------

' Project listboxes columns indexes
Public Enum peCTL_CLSTBX_COLINDXS
    peCTL_CLSTBX_COLINDX_UFDCHC_DATASOURCE = 1
    peCTL_CLSTBX_COLINDX_UFDCHC_CHARTTYPE = 1
    peCTL_CLSTBX_COLINDX_UFDCHC_DSHAPETYPE = 2
    peCTL_CLSTBX_COLINDX_UFDCHC_DATACOLMNINDEX = 1
    peCTL_CLSTBX_COLINDX_UFDCHC_DATAFRAMESUFFIX = 2
    peCTL_CLSTBX_COLINDX_UFFRMT_CALCMODE = 1
    peCTL_CLSTBX_COLINDX_UFFRMT_CALCLVL = 1
    peCTL_CLSTBX_COLINDX_UFFRMT_CALCWEIGHT = 1
    peCTL_CLSTBX_COLINDX_UFFRMT_GSHPSRCSHEET = 1
    peCTL_CLSTBX_COLINDX_ALLUFS_DFLTVALUECOL = 0
    peCTL_CLSTBX_COLINDX_ALLUFS_DFLTKEYCOL = 1
    peCTL_CLSTBX_COLINDX_ALLUFS_MOVEDITEMINFO1 = 0
    peCTL_CLSTBX_COLINDX_ALLUFS_MOVEDITEMINFO2 = 1
    peCTL_CLSTBX_COLINDX_ALLUFS_MOVEDITEMINFO3 = 2
    peCTL_CLSTBX_COLINDX_UFGMOD_SECTRPARENTEDID = 1
    peCTL_CLSTBX_COLINDX_UFMINF_LIBRARY = 2
End Enum


'----------------------------------------------------------
' Properties
'----------------------------------------------------------

''''''''''''''
' Parent
''''''''''''''
Public Property Set Parent(mxParent As mxUForms)
    If (cpParent Is Nothing) Or (mxParent Is Nothing) Then Set cpParent = mxParent
End Property

Public Property Get Parent() As mxUForms
    Set Parent = cpParent
End Property

''''''''''''''
' ParentMap
''''''''''''''
Public Property Set ParentMap(ByVal mxParentMap As mxMap)
    Set cpParentMap = mxParentMap
    If mxParentMap Is Nothing Then
        Set MapIDsHandler = Nothing
    Else
        Set MapIDsHandler = mxParentMap.MapIDsHandler
    End If
End Property

Public Property Get ParentMap() As mxMap
    Set ParentMap = cpParentMap
End Property

''''''''''''''
' MapIDsHandler
''''''''''''''
Private Property Set MapIDsHandler(ByVal mxMapIDsHandler As mxMapIDsHandler)
    Set cpMapIDsHandler = mxMapIDsHandler
End Property

Public Property Get MapIDsHandler() As mxMapIDsHandler
    Set MapIDsHandler = cpMapIDsHandler
End Property

''''''''''''''
' UserForm
''''''''''''''
Public Property Set UserForm(oUserForm As Object)
    Set cpUserForm = oUserForm
    cpUserFormType = TypeName(oUserForm)
    cpName = TypeName(oUserForm)
    InstantiateUfCompanions
End Property

Public Property Get UserForm() As Object
    Set UserForm = cpUserForm
End Property

''''''''''''''
' UserFormType
''''''''''''''
Private Property Let UserFormType(sUserFormType As String)
    cpUserFormType = sUserFormType
End Property

Public Property Get UserFormType() As String
    UserFormType = cpUserFormType
End Property

''''''''''''''
' Name
''''''''''''''
Private Property Let Name(sName As String)
    cpName = sName
End Property

Public Property Get Name() As String
    Name = cpName
End Property

''''''''''''''
' UserFormMxControls
''''''''''''''
Public Property Set UserFormMxControls(cUserFormControls As Collection)
    Set cpUserFormControls = cUserFormControls
End Property

Public Property Get UserFormMxControls() As Collection
    Set UserFormMxControls = cpUserFormControls
End Property

''''''''''''''
' CtrlEventsHandler
''''''''''''''
Public Property Get CtrlEventsHandler() As mxUfCtrlEventsHandlerI
    Set CtrlEventsHandler = cpCtrlEventsHandler
End Property

''''''''''''''
' CtrlEventsBridge
''''''''''''''
Public Property Get CtrlEventsBridge() As mxUfCtrlEventsBridge
    Set CtrlEventsBridge = cpCtrlEventsBridge
End Property

''''''''''''''
' ControlMaxDepthLevel
''''''''''''''
Public Property Let ControlMaxDepthLevel(iControlMaxDepthLevel As Integer)
    cpControlMaxDepthLevel = iControlMaxDepthLevel
End Property

Public Property Get ControlMaxDepthLevel() As Integer
    ControlMaxDepthLevel = cpControlMaxDepthLevel
End Property

''''''''''''''
' DataCounter
''''''''''''''
Public Property Let DataCounter(iDataCounter As Integer)
    cpDataCounter = iDataCounter
End Property

Public Property Get DataCounter() As Integer
    DataCounter = cpDataCounter
End Property

''''''''''''''
' LoadedPages
''''''''''''''
Public Property Set LoadedPages(oLoadedPages As Object) 'scripting.dictionary
    Set cpLoadedPages = oLoadedPages
End Property

Public Property Get LoadedPages() As Object
    Set LoadedPages = cpLoadedPages
End Property

''''''''''''''
' LoadedControls
''''''''''''''
Public Property Set LoadedControls(oLoadedControls As Object) 'scripting.dictionary
    Set cpLoadedControls = oLoadedControls
End Property

Public Property Get LoadedControls() As Object
    Set LoadedControls = cpLoadedControls
End Property

''''''''''''''
' ControlsTable
''''''''''''''
Public Property Set ControlsTable(gpcTbl As gpcTable)
    Set cpControlsTable = gpcTbl
End Property

Public Property Get ControlsTable() As gpcTable
    Set ControlsTable = cpControlsTable
End Property

''''''''''''''
' PreviousPageName
''''''''''''''
Public Property Let PreviousPageName(sPreviousPageName As String)
    cpPreviousPageName = sPreviousPageName
End Property

Public Property Get PreviousPageName() As String
    PreviousPageName = cpPreviousPageName
End Property

''''''''''''''
' PreviousMultipageName
''''''''''''''
Public Property Let PreviousMultipageName(sPreviousMultipageName As String)
    cpPreviousMultipageName = sPreviousMultipageName
End Property

Public Property Get PreviousMultipageName() As String
    PreviousMultipageName = cpPreviousMultipageName
End Property

''''''''''''''
' UnloadCreatingNewDataSource
''''''''''''''
Public Property Let UnloadCreatingNewDataSource(bUnloadCreatingNewDataSource As Boolean)
    cpUnloadCreatingNewDataSource = bUnloadCreatingNewDataSource
End Property

Public Property Get UnloadCreatingNewDataSource() As Boolean
    UnloadCreatingNewDataSource = cpUnloadCreatingNewDataSource
End Property

''''''''''''''
' EventsEnabled
''''''''''''''
Public Property Let EventsEnabled(bEventsEnabled As Boolean)
    cpEventsEnabled = bEventsEnabled
End Property

Public Property Get EventsEnabled() As Boolean
    EventsEnabled = cpEventsEnabled
End Property

''''''''''''''
' SuppressControlEvents
''''''''''''''
'-- True while a page reload writes control values : EventsEnabled does not gate the event dispatch, only
'   the handlers that check it, and every reloaded value would fire the full page machinery
Public Property Let SuppressControlEvents(ByVal bSuppress As Boolean)
    cpSuppressControlEvents = bSuppress
End Property
Public Property Get SuppressControlEvents() As Boolean
    SuppressControlEvents = cpSuppressControlEvents
End Property

''''''''''''''
' LoadingInProgress
''''''''''''''
Public Property Let LoadingInProgress(bLoadingInProgress As Boolean)
    cpLoadingInProgress = bLoadingInProgress
End Property

Public Property Get LoadingInProgress() As Boolean
    LoadingInProgress = cpLoadingInProgress
End Property

''''''''''''''
' CallerControl
''''''''''''''
Public Property Set CallerControl(oCallerControl As Object)
    Set cpCallerControl = oCallerControl
End Property

Public Property Get CallerControl() As Object
    Set CallerControl = cpCallerControl
End Property

''''''''''''''
' CallerControlParentMxUForm
''''''''''''''
Public Property Set CallerControlParentMxUForm(oCallerControlParentMxUForm As Object)
    Set cpCallerControlParentMxUForm = oCallerControlParentMxUForm
End Property

Public Property Get CallerControlParentMxUForm() As Object
    Set CallerControlParentMxUForm = cpCallerControlParentMxUForm
End Property

''''''''''''''
' ListBoxFrom
''''''''''''''
Public Property Set ListBoxFrom(oListBoxFrom As Object)
    Set cpListBoxFrom = oListBoxFrom
End Property

Public Property Get ListBoxFrom() As Object
    Set ListBoxFrom = cpListBoxFrom
End Property

''''''''''''''
' ListBoxTo
''''''''''''''
Public Property Set ListBoxTo(oListBoxTo As Object)
    Set cpListBoxTo = oListBoxTo
End Property

Public Property Get ListBoxTo() As Object
    Set ListBoxTo = cpListBoxTo
End Property

''''''''''''''
' IndexFrom
''''''''''''''
Public Property Let IndexFrom(lIndexFrom As Long)
    cpIndexFrom = lIndexFrom
End Property

Public Property Get IndexFrom() As Long
    IndexFrom = cpIndexFrom
End Property

''''''''''''''
' IndexTo
''''''''''''''
Public Property Let IndexTo(lIndexTo As Long)
    cpIndexTo = lIndexTo
End Property

Public Property Get IndexTo() As Long
    IndexTo = cpIndexTo
End Property

''''''''''''''
' PreviousText
''''''''''''''
Public Property Let PreviousText(sPreviousText As String)
    cpPreviousText = sPreviousText
End Property

Public Property Get PreviousText() As String
    PreviousText = cpPreviousText
End Property

''''''''''''''
' ListBoxFromList
''''''''''''''
Public Property Let ListBoxFromList(ByVal avListBoxFromList)
    cpListBoxFromList = avListBoxFromList
End Property

Public Property Get ListBoxFromList()
    ListBoxFromList = cpListBoxFromList
End Property

''''''''''''''
' PreviousValue
''''''''''''''
Public Property Let PreviousValue(vValue As Variant)
    cpPreviousValue = vValue
End Property

Public Property Get PreviousValue() As Variant
    PreviousValue = cpPreviousValue
End Property

''''''''''''''
' ControlCancel  (used by Bridge/Binder to propagate ByRef Cancel through HandleControlEvent)
''''''''''''''
Public Property Let ControlCancel(bCancel As Boolean)
    cpControlCancel = bCancel
End Property

Public Property Get ControlCancel() As Boolean
    ControlCancel = cpControlCancel
End Property

''''''''''''''
' ControlEffect (used by Bridge/Binder to propagate ByRef Effect through HandleControlEvent)
''''''''''''''
Public Property Let ControlEffect(lEffect As Long)
    cpControlEffect = lEffect
End Property

Public Property Get ControlEffect() As Long
    ControlEffect = cpControlEffect
End Property


'----------------------------------------------------------
' Methods
'----------------------------------------------------------

'----------------------------------------------------------
'-- Purpose       : Deep-copies the controls of a source container into a target,
'                   remapping their IDs to the target DataShapeType token and level.
'                   Used to clone template pages for a new object/type.
'-- Prerequisites : oAllUfControls is the form's Controls ; IDs follow the
'                   MapIDsHandler naming scheme.
'-- Invoked       : Me>ReloadPageControlsProperties ; mxUfCtrlEventsHDataChoice>SersCnt ;
'                   mxUfCtrlEventsHFormatting2>AllLvls_Change, >AllShps_Change, >Objects_Change ;
'                   ufFormatting2>LevelPagesVisibility
'-- Args          : oAllUfControls              - the form's full Controls collection
'                   oSourceContainer            - container whose controls are copied
'                   oTargetControlsRoot         - container receiving the copies
'                   sTargetDataShapeTypeTokenID - target token id for the ID remap
'                   sTargetLevel                - target level (optional ; else source level)
'----------------------------------------------------------
Public Sub CopyControls( _
    ByRef oAllUfControls As Object, _
    ByRef oSourceContainer As Object, _
    ByRef oTargetControlsRoot As Object, _
    ByVal sTargetDataShapeTypeTokenID As String, _
    Optional ByVal sTargetLevel As Variant)

    On Error GoTo ErrH:
    
Dim oCtrl                       As control

Dim oSourceCtrls                As Controls
Dim oTargetContainer            As Object
Dim oTargetCtl                  As control

Dim cControlsContainers         As Collection

Dim aCtrls()
Dim aTmp1()                     As String, aTmp2() As String, aTmp3() As String

Dim sSrcCtlName                 As String, sSrcCtlParentName     As String
Dim sSrcCtlType                 As String, sSrcCtlParentType     As String
Dim sSrcCtlFunction             As String, sSrcCtlParentFunction As String
Dim sSrcCtlLvl                  As String, sSrcCtlParentLvl      As String
Dim sSrcCtlDShpTypeToken        As String
Dim sSrcCtlPrefix               As String, sSrcCtlParentPrefix   As String
Dim sSrcCtlDShpType             As String
Dim sSrcCtlDShpTypeTokenSerial  As String

Dim sTargetCtlName              As String, sTargetCtlParentName  As String
Dim sTargetCtlLvl               As String, sTargetCtlParentLvl   As String
Dim sTargetCtlPrefix            As String
Dim sTargetDShpType             As String
Dim sTargetDShpTypeTokenSerial  As String
Dim sContainerName              As String

Dim lCtlIndex                   As Long
Dim i                           As Long, j As Long
Dim iPageCount                  As Integer

Dim sSplitter                   As String
Dim sSeparator                  As String


    sSplitter = ThisWorkbook.PROJECTFIELDSPLITTER
    sSeparator = Me.MapIDsHandler.IDsDefaultSeparator

'---- Sets container and source variables

    Set cControlsContainers = New Collection
    Set oTargetContainer = oTargetControlsRoot
    Set oSourceCtrls = oSourceContainer.Controls

    '-- Sets aCtrls = array of all controls in the source container
    
    If TypeName(oSourceContainer) = "Page" Then _
      cControlsContainers.Add oSourceContainer.Parent.Name, oSourceContainer.Name
    
    ReDim aCtrls(0 To oSourceContainer.Count - 1)
    
    For Each oCtrl In oSourceContainer.Controls
        Me.ControlMaxDepthLevel = 0
        GetLevel oCtrl
        aCtrls(lCtlIndex) = _
            Me.MapIDsHandler.MakeTwoDigitsSerial(Me.ControlMaxDepthLevel) & sSplitter _
            & oCtrl.Name & sSplitter _
            & oCtrl.Parent.Name
        If TypeName(oCtrl) = "MultiPage" Then
            lCtlIndex = lCtlIndex + 1
            ReDim Preserve aCtrls(LBound(aCtrls) To UBound(aCtrls) + oCtrl.Pages.Count)
            For i = 0 To oCtrl.Pages.Count - 1
                aCtrls(lCtlIndex) = _
                    Me.MapIDsHandler.MakeTwoDigitsSerial(Me.ControlMaxDepthLevel) & sSplitter _
                    & oCtrl.Pages(i).Name & sSplitter _
                    & oCtrl.Name
                cControlsContainers.Add oCtrl.Name, oCtrl.Pages(i).Name
                lCtlIndex = lCtlIndex + 1
            Next i
        Else
            lCtlIndex = lCtlIndex + 1
        End If
    Next

    aCtrls = fmodArraysFunctions.Sort(aCtrls, LBound(aCtrls), UBound(aCtrls))
        
    '-- Sets source control, source parent control and target control variables
    
    For i = LBound(aCtrls) To UBound(aCtrls)
        
        aTmp1 = Split(aCtrls(i), sSplitter)
        sSrcCtlName = aTmp1(1)
        sSrcCtlParentName = aTmp1(2)
        
        ' Source control
        aTmp2 = Split(sSrcCtlName, sSeparator)
        sSrcCtlType = aTmp2(0)
        sSrcCtlFunction = aTmp2(1)
        sSrcCtlLvl = aTmp2(2)
        sSrcCtlDShpTypeToken = sSeparator & aTmp2(3) & sSeparator & aTmp2(4)
        sSrcCtlPrefix = Me.MapIDsHandler.GetControlTypeAndFunction(sSrcCtlName)
        sSrcCtlDShpType = Me.MapIDsHandler.GetDataShapeTypeFromID(sSrcCtlDShpTypeToken)
        sSrcCtlDShpTypeTokenSerial = Me.MapIDsHandler.GetIDSerialID(sSrcCtlDShpTypeToken)
        
        'Source control parent
        aTmp3 = Split(sSrcCtlParentName, sSeparator)
        sSrcCtlParentType = aTmp3(0)
        sSrcCtlParentFunction = aTmp3(1)
        sSrcCtlParentLvl = aTmp3(2)
        sSrcCtlParentPrefix = Me.MapIDsHandler.GetControlTypeAndFunction(sSrcCtlParentName)
        
        'Target control
        If Not IsMissing(sTargetLevel) Then
            sTargetCtlLvl = sTargetLevel
            sTargetCtlParentLvl = sTargetLevel
        Else
            sTargetCtlLvl = sSrcCtlLvl
            sTargetCtlParentLvl = sSrcCtlParentLvl
        End If
        sTargetCtlPrefix = sSrcCtlPrefix
        sTargetDShpTypeTokenSerial = Me.MapIDsHandler.GetIDSerialID(sTargetDataShapeTypeTokenID)
        sTargetDShpType = Me.MapIDsHandler.GetDataShapeTypeFromID(sTargetDataShapeTypeTokenID)
        sTargetCtlName = _
            sTargetCtlPrefix & sSeparator & sTargetCtlLvl & sTargetDShpType & sTargetDShpTypeTokenSerial


'---- Adds controls
        If sSrcCtlType <> Me.MapIDsHandler.SetControlPrefix(peClPage) Then
        
            sTargetCtlParentName = sSrcCtlParentPrefix & sSeparator & sTargetCtlParentLvl & _
                                   sTargetDShpType & sTargetDShpTypeTokenSerial
            
            If oTargetContainer.Name = sTargetCtlParentName Then
                'Nothing
            Else
                If sSrcCtlParentType = Me.MapIDsHandler.SetControlPrefix(peClPage) Then
                    On Error Resume Next
                    sContainerName = vbNullString
                    sContainerName = cControlsContainers(sTargetCtlParentName)
                    Err.Clear
                    On Error GoTo ErrH:
                    If Not sContainerName = vbNullString Then
                    For j = 0 To oAllUfControls(cControlsContainers(sTargetCtlParentName)).Pages.Count - 1
                        If oAllUfControls(cControlsContainers(sTargetCtlParentName)).Pages(j).Name = sTargetCtlParentName Then
                            Set oTargetContainer = oAllUfControls(cControlsContainers(sTargetCtlParentName)).Pages(j)
                        End If
                    Next
                    End If
                Else
                    Set oTargetContainer = oAllUfControls(sTargetCtlParentName)
                End If
            End If
        
            
            With oTargetContainer
                
                On Error Resume Next 'Test if oTargetCtl exists or not. Err.Number = 0 if it exists
                Set oTargetCtl = .Item(sTargetCtlName)
                
                If Err.Number <> 0 Then
                    
                    Err.Clear
                    On Error GoTo ErrH:
                    
                    Set oTargetCtl = .Add("Forms." & TypeName(oSourceCtrls(sSrcCtlName)) & ".1", sTargetCtlName)

                    With oTargetCtl
                        
                        .top = oSourceCtrls(sSrcCtlName).top
                        .Left = oSourceCtrls(sSrcCtlName).Left
                        .Height = oSourceCtrls(sSrcCtlName).Height
                        .Width = oSourceCtrls(sSrcCtlName).Width
                        .Visible = oSourceCtrls(sSrcCtlName).Visible
                        .Enabled = oSourceCtrls(sSrcCtlName).Enabled
                        .ControlTipText = oSourceCtrls(sSrcCtlName).ControlTipText
                        '   SpinButton and ScrollBar have no Font at all, hence On Error Resume Next
                        On Error Resume Next
                        .Font.Name = oSourceCtrls(sSrcCtlName).Font.Name
                        .Font.Size = oSourceCtrls(sSrcCtlName).Font.Size
                        .Font.Bold = oSourceCtrls(sSrcCtlName).Font.Bold
                        .Font.Italic = oSourceCtrls(sSrcCtlName).Font.Italic
                        Err.Clear: On Error GoTo ErrH:
                        
                        Select Case sSrcCtlType
                        
                            Case Me.MapIDsHandler.SetControlPrefix(peCMltpg)
                                
                                .Style = oSourceCtrls(sSrcCtlName).Style
                                .TabOrientation = oSourceCtrls(sSrcCtlName).TabOrientation
                                .TabFixedWidth = oSourceCtrls(sSrcCtlName).TabFixedWidth
                                
                                iPageCount = oAllUfControls(sSrcCtlName).Pages.Count
                                For j = 1 To .Pages.Count - 1 '-1 : leaves one page
                                    .Pages.Remove j
                                Next
                                For j = 1 To iPageCount - 1 '-1 : one page already exists
                                    .Pages.Add
                                Next
                                
                                For j = 0 To iPageCount - 1
                                    .Pages(j).Name = Replace(oAllUfControls(sSrcCtlName).Pages(j).Name, _
                                        sSrcCtlDShpTypeToken, sTargetDataShapeTypeTokenID)
                                    If Not IsMissing(sTargetLevel) Then
                                        Dim sPageLevel As String
                                        sPageLevel = Me.MapIDsHandler.GetLvlFromID(.Pages(j).Name)
                                        .Pages(j).Name = Replace(.Pages(j).Name, _
                                        sPageLevel, sTargetLevel)
                                    End If
                                    .Pages(j).Caption = oAllUfControls(sSrcCtlName).Pages(j).Caption
                                    cControlsContainers.Add oTargetCtl.Name, .Pages(j).Name
                                Next
                            
                            Case Me.MapIDsHandler.SetControlPrefix(peCmdBtn)
                                .Caption = oSourceCtrls(sSrcCtlName).Caption
                                .TabStop = oSourceCtrls(sSrcCtlName).TabStop
                            
                            Case Me.MapIDsHandler.SetControlPrefix(peCOptBt)
                                .Value = oSourceCtrls(sSrcCtlName).Value
                                .Caption = oSourceCtrls(sSrcCtlName).Caption
                                .TextAlign = oSourceCtrls(sSrcCtlName).TextAlign
                                .TripleState = oSourceCtrls(sSrcCtlName).TripleState
                                .TabStop = oSourceCtrls(sSrcCtlName).TabStop
                                                        
                            Case Me.MapIDsHandler.SetControlPrefix(peChkBox)
                                .Value = oSourceCtrls(sSrcCtlName).Value
                                .Caption = oSourceCtrls(sSrcCtlName).Caption
                                .TextAlign = oSourceCtrls(sSrcCtlName).TextAlign
                                .TripleState = oSourceCtrls(sSrcCtlName).TripleState
                                .TabStop = oSourceCtrls(sSrcCtlName).TabStop
                            
                            Case Me.MapIDsHandler.SetControlPrefix(peCLabel), Me.MapIDsHandler.SetControlPrefix(peLabelC)
                                .Caption = oSourceCtrls(sSrcCtlName).Caption
                                .TextAlign = oSourceCtrls(sSrcCtlName).TextAlign
                                
                            Case Me.MapIDsHandler.SetControlPrefix(peCmbBox)
                                .ColumnCount = oSourceCtrls(sSrcCtlName).ColumnCount
                                .ColumnWidths = oSourceCtrls(sSrcCtlName).ColumnWidths
                                .BoundColumn = oSourceCtrls(sSrcCtlName).BoundColumn
                                .TextColumn = oSourceCtrls(sSrcCtlName).TextColumn
                                .Style = oSourceCtrls(sSrcCtlName).Style
                                .ListStyle = oSourceCtrls(sSrcCtlName).ListStyle
                                .MatchRequired = oSourceCtrls(sSrcCtlName).MatchRequired
                                .TabStop = oSourceCtrls(sSrcCtlName).TabStop
                                
                            Case Me.MapIDsHandler.SetControlPrefix(peCSpBtn)
                                .Max = oSourceCtrls(sSrcCtlName).Max
                                .Min = oSourceCtrls(sSrcCtlName).Min
                                .SmallChange = oSourceCtrls(sSrcCtlName).SmallChange
                                .Value = oSourceCtrls(sSrcCtlName).Value
                                .Orientation = oSourceCtrls(sSrcCtlName).Orientation
                                .TabStop = oSourceCtrls(sSrcCtlName).TabStop
                            
                            Case Me.MapIDsHandler.SetControlPrefix(peCSclBr)
                                .Max = oSourceCtrls(sSrcCtlName).Max
                                .Min = oSourceCtrls(sSrcCtlName).Min
                                .SmallChange = oSourceCtrls(sSrcCtlName).SmallChange
                                .Value = oSourceCtrls(sSrcCtlName).Value
                                .TabStop = oSourceCtrls(sSrcCtlName).TabStop
                            
                            Case Me.MapIDsHandler.SetControlPrefix(peFrameC)
                                .BorderStyle = oSourceCtrls(sSrcCtlName).BorderStyle
                                .KeepScrollBarsVisible = oSourceCtrls(sSrcCtlName).KeepScrollBarsVisible
                                .ScrollBars = oSourceCtrls(sSrcCtlName).ScrollBars
                                .ScrollHeight = oSourceCtrls(sSrcCtlName).ScrollHeight
                                .ScrollLeft = oSourceCtrls(sSrcCtlName).ScrollLeft
                                .ScrollTop = oSourceCtrls(sSrcCtlName).ScrollTop
                                .ScrollWidth = oSourceCtrls(sSrcCtlName).ScrollWidth
                                .SpecialEffect = oSourceCtrls(sSrcCtlName).SpecialEffect
                                .Caption = oSourceCtrls(sSrcCtlName).Caption
                            
                            Case Me.MapIDsHandler.SetControlPrefix(peCLstBx)
                                .MultiSelect = oSourceCtrls(sSrcCtlName).MultiSelect
                                .IntegralHeight = oSourceCtrls(sSrcCtlName).IntegralHeight
                                .TabStop = oSourceCtrls(sSrcCtlName).TabStop
                            
                            Case Else
                                .TabStop = oSourceCtrls(sSrcCtlName).TabStop
                                
                        End Select
                          
                    End With
                    
                ' Registers new control as mxUfCtrlEventsDispatcher in dedicated UForm collection
                    Me.RegisterControlAsMxControl Me.UserFormMxControls, oTargetCtl
                                            
                Else
                    On Error GoTo ErrH:
                End If
            
            End With
                        
        End If

    Next i

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUForm.CopyControls", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Computes a control's nesting depth by walking up its Parent
'                   chain, storing the deepest level in Me.ControlMaxDepthLevel.
'-- Prerequisites : Me.ControlMaxDepthLevel reset to 0 by the caller.
'-- Invoked       : Me>CopyControls
'-- Args          : oCtrl - control whose depth is measured
'----------------------------------------------------------
Private Sub GetLevel(ByRef oCtrl As control)

    On Error GoTo ErrH:
    
Dim oCtlParent As control

    On Error Resume Next
    Set oCtlParent = oCtrl.Parent
    Err.Clear: On Error GoTo ErrH:
    If Not oCtlParent Is Nothing Then
        GetLevel oCtlParent
        Me.ControlMaxDepthLevel = Me.ControlMaxDepthLevel + 1
    End If

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUForm.GetLevel", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Snapshots every control's state (value / visible / enabled /
'                   parent) into Me.ControlsTable. For ufFormatting2, skips template
'                   controls.
'-- Prerequisites : Me.ControlsTable initialized (Class_Initialize).
'-- Invoked       : mxUfCtrlEventsHFormatting2>HandlePreviousPageControls ;
'                   ufFormatting2>UserForm_Activate, >UserForm_QueryClose
'-- Args          : oContainer - container to scan (optional ; else the whole form)
'----------------------------------------------------------
Public Sub PopulateControlsTable(Optional ByRef oContainer As control)

    On Error GoTo ErrH:

Dim oCtrls      As Controls
Dim oCtrl       As control
Dim i           As Long
Dim bNewControl As Boolean, bNewControl2 As Boolean

    If oContainer Is Nothing Then Set oCtrls = Me.UserForm.Controls Else Set oCtrls = oContainer.Controls
    
    Select Case TypeName(Me.UserForm)
    
    Case "ufFormatting2"
    
        For Each oCtrl In oCtrls
            'N.B:skips template controls
            If Val(Me.MapIDsHandler.GetLvlFromID(oCtrl.Name)) = peOBJ_UFFRMT_PGETYPE_LVLTEMPLATE _
                Or Val(Me.MapIDsHandler.GetLvlFromID(oCtrl.Name)) = peOBJ_UFFRMT_PGETYPE_LVLSTMPLATE Then
                'nothing
            Else
                bNewControl = Not (Me.ControlsTable.RowsHeaders.Exists(oCtrl.Name))
                If TypeOf oCtrl Is MultiPage Then
                    For i = 0 To oCtrl.Pages.Count - 1
                        bNewControl2 = Not (Me.ControlsTable.RowsHeaders.Exists(oCtrl.Pages(i).Name))
                        SaveControlProperties oCtrl.Pages(i), bNewControl2
                    Next
                    End If
                SaveControlProperties oCtrl, bNewControl
            End If
        Next
    
    Case Else
        For Each oCtrl In oCtrls
            bNewControl = Not (Me.ControlsTable.RowsHeaders.Exists(oCtrl.Name))
            SaveControlProperties oCtrl, bNewControl
        Next

    End Select

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUForm.PopulateControlsTable", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Refreshes one control's row in Me.ControlsTable (no-op while
'                   loading).
'-- Prerequisites : Me.ControlsTable initialized.
'-- Invoked       : mxUfCtrlEventsHFormatting2 (65 procedures)
'-- Args          : oCtrl - the control whose state to refresh
'----------------------------------------------------------
Public Sub UpdateControlsTable(ByRef oCtrl As Object) ' MSForms.control)

    On Error GoTo ErrH:

Dim bNewControl As Boolean

    If Me.LoadingInProgress Then GoTo ESub:

    bNewControl = Not (Me.ControlsTable.RowsHeaders.Exists(oCtrl.Name))
    SaveControlProperties oCtrl, bNewControl

ESub:
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUForm.UpdateControlsTable", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Writes one control's value / enabled / visible to
'                   Me.ControlsTable (adds a row if bNewControl, else updates).
'                   No-op while loading.
'-- Prerequisites : Me.ControlsTable initialized.
'-- Invoked       : Me>PopulateControlsTable, >UpdateControlsTable
'-- Args          : oCtrl       - control to persist
'                   bNewControl - True to add a row, False to update the existing one
'----------------------------------------------------------
Private Sub SaveControlProperties(ByRef oCtrl As Object, bNewControl As Boolean)

    On Error GoTo ErrH:
    
Dim sCtlName    As String
Dim vValue      As Variant

    If Me.LoadingInProgress Then GoTo ESub:

    sCtlName = oCtrl.Name
            
    With Me.ControlsTable
        
        If Not bNewControl Then
        
            'control value
            Select Case TypeName(oCtrl)
                Case "Label", "CommandButton", "Frame"
                    vValue = oCtrl.Caption
                Case "TextBox"
                    If IsNumeric(oCtrl.Value) Then
                        vValue = Val(Me.ParentMap.Parent.MapsNumbersUtils.SetDecimalSeparatorToDot(oCtrl.Value))
                    Else
                        vValue = oCtrl.Value
                    End If
                Case "ComboBox", "ListBox"
                    vValue = oCtrl.ListIndex
                Case "CheckBox", "SpinButton", "ScrollBar", "OptionButton", "ToggleButton"
                    vValue = oCtrl.Value
                Case "MultiPage"
                    vValue = oCtrl.Value
                Case "Page"
                    vValue = ""
                Case Else
                    'Nothing
            End Select
            .Item(ceCONTROLVALUE, sCtlName) = vValue
            
            'control enabled
            .Item(ceCONTROLENABLED, sCtlName) = oCtrl.Enabled
            
            'control visible
            .Item(ceCONTROLVISIBLE, sCtlName) = oCtrl.Visible
            
        Else
                    
            'parent control name
            .AddToList cePARENTCONTROLNAME, sCtlName, oCtrl.Parent.Name
            
            'control value
            Select Case TypeName(oCtrl)
                Case "Label", "CommandButton", "Frame"
                    .AddToList ceCONTROLVALUE, sCtlName, oCtrl.Caption
                Case "TextBox"
                    If IsNumeric(oCtrl.Value) Then
                        .AddToList ceCONTROLVALUE, sCtlName, Val(Me.ParentMap.Parent.MapsNumbersUtils.SetDecimalSeparatorToDot(oCtrl.Value))
                    Else
                        .AddToList ceCONTROLVALUE, sCtlName, oCtrl.Value
                    End If
                Case "ComboBox", "ListBox"
                    .AddToList ceCONTROLVALUE, sCtlName, oCtrl.ListIndex
                Case "CheckBox", "SpinButton", "ScrollBar", "OptionButton", "ToggleButton"
                    .AddToList ceCONTROLVALUE, sCtlName, oCtrl.Value
                Case "MultiPage"
                    .AddToList ceCONTROLVALUE, sCtlName, oCtrl.Value
                Case "Page"
                    .AddToList ceCONTROLVALUE, sCtlName, ""
                Case Else
                    
            End Select
            
            'control enabled
            .AddToList ceCONTROLENABLED, sCtlName, oCtrl.Enabled
            
            'control visible
            .AddToList ceCONTROLVISIBLE, sCtlName, oCtrl.Visible
    
        End If
    
    End With

ESub:
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUForm.SaveControlProperties", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Gives a control the value of another control of the same type : on the form
'                   if it is there, and in Me.ControlsTable if it has a row
'-- Prerequisites : control events suppressed by the caller (Me.SuppressControlEvents)
'-- Invoked       : mxUfCtrlEventsHFormatting2>CopyChartPageControls
'-- Args          : sSourceName - the control whose value is copied
'                   sTargetName - the control that receives it
'-- N.B           : the controls of a dynamic page come and go : each of the two may be on the form, in
'                   the table, in both or nowhere. The form is read first, the row of a deselected option
'                   button is only refreshed when its page is left. A source found nowhere has nothing to
'                   give ; a target found nowhere is served when its page opens
'                   (mxUfCtrlEventsHFormatting2>SetControlsAtPageLoading)
'----------------------------------------------------------
Public Sub CopyControlValue(ByVal sSourceName As String, ByVal sTargetName As String)

    On Error GoTo ErrH:

Dim oSource As Object
Dim oTarget As Object
Dim vValue  As Variant

'---- The value : on the form, else in the table
    Set oSource = GetLiveControl(sSourceName)
    If Not oSource Is Nothing Then
        If TypeName(oSource) = "Label" Then vValue = oSource.Caption Else vValue = oSource.Value
    ElseIf Me.ControlsTable.RowsHeaders.Exists(sSourceName) Then
        vValue = ReloadControlValue(sSourceName)
    Else
        Exit Sub
    End If

'---- The target : on the form, and in the table
    Set oTarget = GetLiveControl(sTargetName)
    If Not oTarget Is Nothing Then
        If TypeName(oTarget) = "Label" Then oTarget.Caption = vValue Else oTarget.Value = vValue
    End If
    If Me.ControlsTable.RowsHeaders.Exists(sTargetName) Then Me.ControlsTable.Item(ceCONTROLVALUE, sTargetName) = vValue

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUForm.CopyControlValue --> " & sSourceName & " > " & sTargetName, Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Returns a control if it is on the form
'-- Prerequisites : none
'-- Invoked       : Me>CopyControlValue ; mxUfCtrlEventsHFormatting2>TestCircularityInPositions
'-- Args          : sControlName - the control name
'-- Returns       : the control, or Nothing : on a dynamic page, its absence is a normal state
'----------------------------------------------------------
Public Function GetLiveControl(ByVal sControlName As String) As Object

    On Error Resume Next
    Set GetLiveControl = Me.UserForm.Controls(sControlName)
    Err.Clear

End Function

'----------------------------------------------------------
'-- Purpose       : Restores the saved state of the controls on a page, building
'                   dynamic object/token pages on demand. Recursive over nested
'                   containers (multipages, frames).
'-- Prerequisites : populated Me.ControlsTable.
'-- Invoked       : Me>ReloadAllPendingPages ; mxUfCtrlEventsHFormatting2>AllLvls_Change,
'                   >AllShps_Change, >Objects_Change, >SetControlsAtPageLoading, ufFormatting2>UserForm_Activate
'-- Args          : oContainerPage - the page whose controls are reloaded
'----------------------------------------------------------
'TOIMPROVE(feat.): only handles ufFormatting2 - generalize ?
Public Sub ReloadPageControlsProperties(ByRef oContainerPage As Object)
    On Error GoTo ErrH:

Dim oTemplatePageControls   As Controls
Dim oObjectsMltpg           As control
Dim oCtrl                   As control, oCtrl2 As control
Dim mxDShpType              As mxDataShapeType
Dim sTokenID                As String, sTypeID As String
Dim sObjectsMtlpgName       As String
Dim sLvl                    As String
Dim asTmp()                 As String
Dim iPagesCount             As Long, i As Long

    ReDim asTmp(0 To 0)
            
    For Each oCtrl In oContainerPage.Controls
        
        If oCtrl.Parent.Name = oContainerPage.Name Then 'N.B:realoading procedure is recursive, no need to reload controls but immediate children
        
        'Skips template controls
        If Not Me.MapIDsHandler.HasIDSuffix(oCtrl.Name, Me.MapIDsHandler.SetDataShapeTypeTokenSerialIDTemplate) Then
            
            If Me.ControlsTable.RowsHeaders.Exists(oCtrl.Name) Then

            If Not Me.LoadedControls.Exists(oCtrl.Name) Then
                
                ReloadControlProperties oCtrl

            '----- Specific case of multipages
                
                If TypeName(oCtrl) = "MultiPage" Then
                        
                    With oCtrl.SelectedItem
    
                        If Me.LoadedPages.Exists(.Name) Then
                            
                        '---- if controls on page are dynamic but have not been added then add them
                            If Me.LoadedPages(.Name) And .Controls.Count = 0 Then
                              
                                'Only for AllLevels multipage
                                If Me.MapIDsHandler.IsControlFunction(.Name, peAllLvls) Then
                                
                                sTokenID = Me.MapIDsHandler.GetDataShapeTypeTokenID(.Name)
                                sTypeID = Me.MapIDsHandler.GetDataShapeTypeFromID(.Name)
                                sLvl = Me.MapIDsHandler.GetLvlFromID(.Name)
                                                            
                            '-- Copies controls
                                Dim oMp As MSForms.MultiPage, iPageIndex As Long
                                If Not Me.MapIDsHandler.IsType(sTokenID, peSector, peLabel) _
                                 And Not Me.MapIDsHandler.IsType(sTokenID, peSector, peShape) Then
                                    iPageIndex = 0
                                    'CMltpg_AllLvls_A_sctClr_TMP
                                    Set oMp = Me.UserForm.Controls(Me.MapIDsHandler.SetControlPrefix( _
                                        peCMltpg, peAllLvls) & Me.MapIDsHandler.SetIDLevelID(peAllLevels) & _
                                        Me.MapIDsHandler.GetIDWithoutSerialID(sTokenID) & Me.MapIDsHandler.SetDataShapeTypeTokenSerialIDTemplate)
                                Else
                                    iPageIndex = peOBJ_UFFRMT_PGETYPE_LVLTEMPLATE
                                    Set oMp = oCtrl
                                End If

                                CopyControls _
                                    Me.UserForm.Controls, oMp.Pages(iPageIndex), oCtrl.Pages(oCtrl.Value), sTokenID, sLvl
                                
                            '-- Duplicates Mltpg_Objects pages if necessary
                                
                                '- Sets Mltpg_Objects pages count according to DShpType.Tokens count
                                iPagesCount = 0
                                 'TOIMPROVE(feat.):sectors layers
                                If Me.MapIDsHandler.IsType(sTypeID, peSector, peShape) Then
                                    asTmp(iPagesCount) = Me.MapIDsHandler.SetSuffixDefaultSectorShapeSuffix
                                    iPagesCount = iPagesCount + 1
                                    ReDim Preserve asTmp(0 To iPagesCount)
                                Else
                                    '-- the type instance of the page. The sector-labels page alone is static, named with
                                    '   the "all" token (_sctLbl_AAA) : its instance is the single _sctLbl_T00
                                    If Me.MapIDsHandler.IsType(sTokenID, peSector, peLabel) Then
                                        Set mxDShpType = Me.ParentMap.DataShapeTypes(Me.MapIDsHandler.SetSectorLabelTypeID)
                                    Else
                                        Set mxDShpType = Me.ParentMap.DataShapeTypes(sTokenID)
                                    End If
                                    For i = mxDShpType.Tokens.Count To 1 Step -1
                                        asTmp(iPagesCount) = mxDShpType.Tokens.Item(i).TokenID
                                        iPagesCount = iPagesCount + 1
                                        ReDim Preserve asTmp(0 To iPagesCount)
                                    Next
                                End If
                                
                                '- Adds pages
                                sObjectsMtlpgName = _
                                    Me.MapIDsHandler.SetControlPrefix(peCMltpg, peObjects) & sLvl & sTokenID 'CMltpg_Objects_L_xxxXxx_AAA
                                Set oObjectsMltpg = Me.UserForm.Controls(sObjectsMtlpgName)
                                Set oTemplatePageControls = oObjectsMltpg.Pages(peOBJ_UFFRMT_PGETYPE_OBJTEMPLATE).Controls
                                With oObjectsMltpg
                                Dim sPgeCption As String
                                For i = 1 To iPagesCount
                                    .Pages.Add
                                    .Pages(i).Name = Me.MapIDsHandler.GetIDWithoutSuffix(.Pages(peOBJ_UFFRMT_PGETYPE_OBJTEMPLATE).Name) & asTmp(i - 1)
                                    If Me.MapIDsHandler.GetMapObjectType(asTmp(i - 1)) = peContainerObjType Then
                                        sPgeCption = ThisWorkbook.Maps.MapsLocalizer.GetText("UFM_UFFORMTG_CTL_CPTN_CHARTPAGE")
                                    Else
                                        If Me.MapIDsHandler.GetMapObjectType(asTmp(i - 1)) = peContainerObjType Then
                                        sPgeCption = Me.ParentMap.DataShapeTypes(Me.ParentMap.DataShapeTypes.DataShapeTypeTokenTypeIDs(asTmp(i - 1))).Tokens.Item(asTmp(i - 1)).DataLabel
                                        Else
                                        sPgeCption = ThisWorkbook.Maps.MapsLocalizer.GetText("UFM_UFFORMTG_CTL_CPTN_SECTORSPAGE")
                                        End If
                                    End If
                                    .Pages(i).Caption = sPgeCption
                                Next
                                End With
                                
                                '- Selects the start page, then hides the template page (Me>SetObjectsMultipageStartPage)
                                SetObjectsMultipageStartPage oObjectsMltpg
                                oObjectsMltpg.Pages(peOBJ_UFFRMT_PGETYPE_OBJTEMPLATE).Visible = False
                                
                                
                                '- Adds page in mxParentUForm.LoadedPages as true = controls are dynamically added
                                If Not Me.LoadedPages.Exists(.Name) Then Me.LoadedPages.Add .Name, True
                            
                                End If
                            End If
                              
                        End If
                        
                        
                        '---- Reloads controls properties
                        For i = 0 To oCtrl.Pages.Count - 1
                            If oCtrl.Pages(i).Visible = True Then
                            If Not Me.LoadedPages.Exists(oCtrl.Pages(i).Name) Then
                                ReloadPageControlsProperties oCtrl.Pages(i) 'all pages
                                Me.LoadedPages.Add oCtrl.Pages(i).Name, False
                            End If
                            End If
                        Next i
                    
                    End With
            
            '----- Specific case of multipages (end)
            
            '----- Specific case of frames
                ElseIf TypeName(oCtrl) = "Frame" Then
                    
                    For Each oCtrl2 In oCtrl.Controls
                        ReloadControlProperties oCtrl2
                    Next
                
                End If
            '----- Specific case of frames (end)
                
            End If
                
            End If
            
        End If
        
        End If
        
    Next
    
    'Reloads page enabled and visible properties only if form has been saved previously - and only
    'when the page itself was saved : the page of a data type added since the last save is not in
    'the table, and keeps its defaults like its controls do (the same test as the loop above)
    If Me.LoadingInProgress And Me.ControlsTable.RowsHeaders.Exists(oContainerPage.Name) Then _
        ReloadControlProperties oContainerPage
        
    Exit Sub
    
ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUForm.ReloadPageControlsProperties ---> " & oContainerPage.Name, Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Restores one control's saved state (value / visible /
'                   enabled) from Me.ControlsTable. Refills dynamic ShapeOrder
'                   listboxes when needed.
'-- Prerequisites : the control exists in Me.ControlsTable.
'-- Invoked       : Me>ReloadPageControlsProperties
'-- Args          : oCtrl - control whose properties to reload
'----------------------------------------------------------
Private Sub ReloadControlProperties(ByRef oCtrl As Object)

    On Error GoTo ErrH:
        
Dim gpcSLst          As gpcSortableList
Dim vMpShp           As Variant
Dim avTmp()
Dim avRows()         As Variant
Dim sLvl             As String
Dim sTypeTokenID     As String
Dim sCtrlDShpType    As String
Dim sSectorShapeType As String
Dim sShapeDShpType   As String
Dim lPostn           As Long
Dim lNewListIndex    As Long
Dim bPrevSuppress    As Boolean
Dim iLstCnt          As Long
Dim i                As Long, j As Long

    bPrevSuppress = Me.SuppressControlEvents
    Me.SuppressControlEvents = True
    
    Set gpcSLst = New gpcSortableList
        
    With oCtrl
            
        .Enabled = Me.ControlsTable(ceCONTROLENABLED, .Name)
        .Visible = Me.ControlsTable(ceCONTROLVISIBLE, .Name)
        Select Case TypeName(oCtrl)
            Case "Label"
                '-- only a read-out label (CLabel) carries state in its caption. Every other caption is
                '   interface text, set by LocalizeForm
                If Me.MapIDsHandler.HasControlPrefix(.Name, peCLabel) Then .Caption = ReloadControlValue(.Name)
            Case "CommandButton", "Frame"
                '-- interface text only : never restored (see above)
            Case "TextBox"
                If IsNumeric(ReloadControlValue(.Name)) Then
                    .Value = CDbl(Val(Me.ParentMap.Parent.MapsNumbersUtils.SetDecimalSeparatorToComma(ReloadControlValue(.Name))))
                Else
                    .Value = ReloadControlValue(.Name)
                End If
            Case "ComboBox"
                .ListIndex = ReloadControlValue(.Name)
            Case "ListBox"
                
                iLstCnt = -1
                iLstCnt = oCtrl.ListCount - 1
                If iLstCnt = -1 Then
                    
                    With ThisWorkbook.Maps.ActiveMap.MapIDsHandler
                    'Fills ShapeOrder ListBox in case form opens on a page with such ha listbox (otherwise ListBox is filled at page reloading)
                    If .HasControlPrefix(oCtrl.Name, peCLstBx, peShpOrdr) Then

                    sTypeTokenID = .GetDataShapeTypeTokenID(oCtrl.Name)
                    gpcSLst.Clear
                    i = 0
                    sLvl = .GetLvlFromID(oCtrl.Name)
                    sCtrlDShpType = .GetDataShapeTypeFromID(oCtrl.Name)
                    sSectorShapeType = .SetMapShapeType(peSector, peShape)
                    If .GetIDSerialID(sTypeTokenID) = .SetDataShapeTypeTokenSerialIDAll _
                      Or .GetMapObjectType(sTypeTokenID) = peSectorObjType Then
                        For Each vMpShp In Me.ParentMap.MapShapes
                            sShapeDShpType = .GetDataShapeTypeFromID(vMpShp.InstanceUID)
                            If sShapeDShpType = sCtrlDShpType Then
                                If sShapeDShpType = sSectorShapeType Then
                                    If vMpShp.IsMain Then
                                        lPostn = Me.ShapeZOrder(vMpShp.InstanceUID)
                                        'N.B:gpcSortableList is used so as to add items to the listbox in a sorted order and to avoid duplicates
                                        gpcSLst.Add lPostn, vMpShp.InstanceUID
                                    End If
                                Else
                                    lPostn = Me.ShapeZOrder(vMpShp.InstanceUID)
                                    'N.B:gpcSortableList is used so as to add items to the listbox in a sorted order and to avoid duplicates
                                    gpcSLst.Add lPostn, vMpShp.InstanceUID
                                End If
                            End If
                        Next
                    Else
                        avTmp = Me.ParentMap.MapShapes.ByLevelAndTypeTokenID(sLvl, sTypeTokenID)
                        If Not fmodArraysFunctions.IsArrayEmpty(avTmp) Then
                            '-- latent fixed : the For Each was missing (the branch tested the
                            '   stale vMpShp left over from the branch above)
                            For Each vMpShp In avTmp
                                sShapeDShpType = .GetDataShapeTypeFromID(vMpShp.InstanceUID)
                                If sShapeDShpType = sSectorShapeType Then
                                    If vMpShp.IsMain Then
                                        lPostn = Me.ShapeZOrder(vMpShp.InstanceUID)
                                         gpcSLst.Add lPostn, vMpShp.InstanceUID
                                    End If
                                Else
                                    lPostn = Me.ShapeZOrder(vMpShp.InstanceUID)
                                     gpcSLst.Add lPostn, vMpShp.InstanceUID
                                End If
                            Next vMpShp
                        End If
                    End If

                    gpcSLst.Sort , , 1

                    '-- one-shot List assignment, far faster than AddItem row by row. 10 columns = AddItem's
                    '   storage shape
                    If gpcSLst.Count > 0 Then
                        ReDim avRows(0 To gpcSLst.Count - 1, 0 To 9)
                        For j = gpcSLst.Count To 1 Step -1
                            avRows(i, 0) = Me.ParentMap.MapShapes(gpcSLst.GetByIndex(j)).GetLabelFromShapeID
                            avRows(i, peCTL_CLSTBX_COLINDX_ALLUFS_MOVEDITEMINFO2) = gpcSLst.GetByIndex(j)
                            avRows(i, peCTL_CLSTBX_COLINDX_ALLUFS_MOVEDITEMINFO3) = gpcSLst.GetKey(j)
                            i = i + 1
                        Next
                        oCtrl.List = avRows
                    End If
                    End If
                    End With
                    
                    iLstCnt = 0
                    
                End If
                If iLstCnt >= 0 Then
                    lNewListIndex = ReloadControlValue(.Name)
                If .ListIndex <> lNewListIndex Then .ListIndex = lNewListIndex
                End If
            Case "CheckBox", "SpinButton", "ScrollBar", "OptionButton", "ToggleButton"
                .Value = ReloadControlValue(.Name)
            Case "MultiPage"
                Dim vLoadedValue As Variant
                vLoadedValue = ReloadControlValue(.Name)
                If .Value <> vLoadedValue Then
                    .Value = vLoadedValue
                End If
        End Select
    
        If Me.LoadedControls.Exists(.Name) Then
            Me.SuppressControlEvents = bPrevSuppress
            Exit Sub
        End If
        
        Me.LoadedControls.Add .Name, True
        
    End With
    
    Me.SuppressControlEvents = bPrevSuppress
    
    Exit Sub

ErrH:
    Me.SuppressControlEvents = bPrevSuppress
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUForm.ReloadControlProperties --> control name : " & oCtrl.Name, Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Reads a control's saved value from Me.ControlsTable.
'-- Prerequisites : the control exists in Me.ControlsTable.
'-- Invoked       : Me>CopyControlValue, >ReloadControlProperties ; mxUfCtrlEventsHFormatting2>PositnP,
'                   >SetPosn, >TestCircularityInPositions ; ufFormatting2>UserForm_Activate
'-- Args          : sControlID - control name / ID
'-- Returns       : the control's saved value
'----------------------------------------------------------
Public Function ReloadControlValue(ByVal sControlID As String) As Variant

    On Error GoTo ErrH:
    
    ReloadControlValue = Me.ControlsTable(ceCONTROLVALUE, sControlID)
    
    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUForm.ReloadControlValue --> control name : " & sControlID, Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Restores an objects multipage's pages and selects its start page, from the
'                   controls table only : each page's saved Enabled, then the saved page when the
'                   table holds a real one ; else the chart page ; else the first enabled page
'-- Prerequisites : oObjectsMltpg's pages are added, its template page still selected and visible
'-- Invoked       : Me>ReloadPageControlsProperties ; mxUfCtrlEventsHFormatting2>AllLvls_Change
'-- Args          : oObjectsMltpg - the objects multipage (CMltpg_Objects_<level>_<type>)
'-- N.B           : called before the template page is hidden : selecting the start page triggers
'                   Objects_Change, which loads it, and the template then hides without a second change.
'                   Nothing is read on the map : a data page disabled by its chart's visibility box
'                   (ShpVisb_Click) is saved so
'----------------------------------------------------------
Public Sub SetObjectsMultipageStartPage(ByVal oObjectsMltpg As MSForms.MultiPage)

    On Error GoTo ErrH:

Dim lStartPage  As Long
Dim lSavedPage  As Long
Dim sTok        As String
Dim i           As Long

    lStartPage = peOBJ_UFFRMT_PGETYPE_OBJTEMPLATE     'the template = no start page found yet

'---- The pages, enabled as saved
    For i = peOBJ_UFFRMT_PGETYPE_OBJTEMPLATE + 1 To oObjectsMltpg.Pages.Count - 1
        With oObjectsMltpg.Pages(i)
        If Me.ControlsTable.RowsHeaders.Exists(.Name) Then .Enabled = Me.ControlsTable(ceCONTROLENABLED, .Name)
        End With
    Next

'---- The saved page, when the table holds a real one
    If Me.ControlsTable.RowsHeaders.Exists(oObjectsMltpg.Name) Then
        lSavedPage = CLng(Me.ControlsTable(ceCONTROLVALUE, oObjectsMltpg.Name))
        If lSavedPage > peOBJ_UFFRMT_PGETYPE_OBJTEMPLATE And lSavedPage < oObjectsMltpg.Pages.Count Then
            If oObjectsMltpg.Pages(lSavedPage).Enabled Then lStartPage = lSavedPage
        End If
    End If

'---- Else the chart page
    If lStartPage = peOBJ_UFFRMT_PGETYPE_OBJTEMPLATE Then
        For i = peOBJ_UFFRMT_PGETYPE_OBJTEMPLATE + 1 To oObjectsMltpg.Pages.Count - 1
            sTok = Me.MapIDsHandler.GetDataShapeTypeTokenID(oObjectsMltpg.Pages(i).Name)
            If Len(sTok) > 0 Then
                If Me.MapIDsHandler.GetMapObjectType(sTok) = peContainerObjType Then
                    lStartPage = i
                    Exit For
                End If
            End If
        Next
    End If

'---- Else the first enabled page (sectors, labels : no chart page)
    If lStartPage = peOBJ_UFFRMT_PGETYPE_OBJTEMPLATE Then
        For i = peOBJ_UFFRMT_PGETYPE_OBJTEMPLATE + 1 To oObjectsMltpg.Pages.Count - 1
            If oObjectsMltpg.Pages(i).Enabled Then
                lStartPage = i
                Exit For
            End If
        Next
    End If

    If lStartPage <> peOBJ_UFFRMT_PGETYPE_OBJTEMPLATE Then oObjectsMltpg.Value = lStartPage

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUForm.SetObjectsMultipageStartPage", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Marks one top-level page whose Activate reload is deferred (lazy)
'-- Invoked       : ufFormatting2>UserForm_Activate
'----------------------------------------------------------
Public Sub MarkPageReloadPending(ByVal sPageName As String)
    If cpPendingReloadPages Is Nothing Then Set cpPendingReloadPages = New gpcDictionary
    cpPendingReloadPages(sPageName) = True
End Sub

Public Property Get HasPendingReloads() As Boolean
    If Not cpPendingReloadPages Is Nothing Then HasPendingReloads = cpPendingReloadPages.Count > 0
End Property

'----------------------------------------------------------
'-- Purpose       : Pays every still-deferred page reload, through the same proven
'                   ReloadPageControlsProperties, under LoadingInProgress. Invoked while
'                   the pages are not displayed (MouseDown fires before the Change ;
'                   QueryClose) : same conditions as the Activate-time reload
'-- Invoked       : mxUfCtrlEventsHFormatting2>AllShps_Change, >AllShps_MouseDown ;
'                   ufFormatting2>UserForm_QueryClose
'-- Args          : oTopLvlMltpg - the top-level multipage
'----------------------------------------------------------
Public Sub ReloadAllPendingPages(ByRef oTopLvlMltpg As MSForms.MultiPage)

    On Error GoTo ErrH:

Dim i As Long
Dim bLoadingInProgress As Boolean

    If Not Me.HasPendingReloads Then Exit Sub

    bLoadingInProgress = Me.LoadingInProgress
    Me.LoadingInProgress = True
    For i = 0 To oTopLvlMltpg.Pages.Count - 1
        If cpPendingReloadPages.Exists(oTopLvlMltpg.Pages(i).Name) Then
            cpPendingReloadPages.Remove oTopLvlMltpg.Pages(i).Name
            ReloadPageControlsProperties oTopLvlMltpg.Pages(i)
        End If
    Next i
    Me.LoadingInProgress = bLoadingInProgress

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUForm.ReloadAllPendingPages", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Registers every control of the form as an event dispatcher
'                   (mxUfCtrlEventsDispatcher) in the target collection.
'-- Prerequisites : Me.UserForm is set.
'-- Invoked       : ufDataChoice>UserForm_Activate ; ufFormatting2>UserForm_Activate ;
'                   ufGroupsModification>UserForm_Activate ; ufImportFormatting>UserForm_Activate ;
'                   ufReloadShapesAttributes>UserForm_Activate ;
'                   ufShapesVisibility>UserForm_Activate
'-- Args          : cTargetCollection - collection receiving the wrapped controls
'----------------------------------------------------------
Public Sub RegisterControlsAsMxControl(cTargetCollection As Collection)

    On Error GoTo ErrH:
    
Dim oCtrl   As control

    For Each oCtrl In Me.UserForm.Controls
        RegisterControlAsMxControl cTargetCollection, oCtrl
    Next oCtrl

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUForm.RegisterControlsAsMxControl", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Registers one control as an event dispatcher
'                   (mxUfCtrlEventsDispatcher) in the target collection, enabling
'                   control-event watching. No-op if already registered.
'-- Prerequisites : none
'-- Invoked       : Me>CopyControls, >RegisterControlsAsMxControl ;
'                   mxUfCtrlEventsHDataChoice>ObjtCnt, >RenameUfDChoiceCmbBoxesAndLbls, >SersCnt ;
'                   mxUfCtrlEventsHFormatting2>BuildColorsBoundsTextBoxes
'-- Args          : cTargetCollection - target collection of dispatchers
'                   oTargetControl    - the control to register
'----------------------------------------------------------
Public Sub RegisterControlAsMxControl( _
    cTargetCollection As Collection, _
    oTargetControl As control)

    On Error GoTo ErrH:
    
Dim mxCtrl   As mxUfCtrlEventsDispatcher
Dim mxPrntMp As mxMap


    On Error Resume Next
    Set mxCtrl = cTargetCollection(oTargetControl.Name)
    If Err.Number <> 0 Then
        Err.Clear
        On Error GoTo ErrH:
        Set mxPrntMp = Me.Parent.Parent
        Set mxCtrl = New mxUfCtrlEventsDispatcher
        With mxCtrl
        Set .ParentMap = mxPrntMp
        Set .MapIDsHandler = mxPrntMp.MapIDsHandler
        Set .CurrentControl = oTargetControl
        Set .ParentMxUForm = Me.Parent(TypeName(Me.UserForm))
        End With
        cTargetCollection.Add mxCtrl, oTargetControl.Name
    End If

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUForm.RegisterControlAsMxControl", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Instantiates the per-userform companions :
'                   - CtrlEventsHandler (matches cpUserFormType)
'                   - CtrlEventsBridge (always instantiated, started lazily by userforms that need pseudo-events)
'-- Prerequisites : cpUserFormType set
'-- Invoked       : Me>UserForm
'-- Args          : none
'----------------------------------------------------------
Private Sub InstantiateUfCompanions()

    On Error GoTo ErrH:

    '---- CtrlEventsHandler : per-userform implementation
    Select Case cpUserFormType

        Case "ufFormatting2"
            Dim mxUfHF2 As mxUfCtrlEventsHandlerI
            Set mxUfHF2 = New mxUfCtrlEventsHFormatting2
            Set mxUfHF2.ParentMxUForm = Me
            Set cpCtrlEventsHandler = mxUfHF2

        Case "ufDataChoice"
            Dim mxUfHDC As mxUfCtrlEventsHandlerI
            Set mxUfHDC = New mxUfCtrlEventsHDataChoice
            Set mxUfHDC.ParentMxUForm = Me
            Set cpCtrlEventsHandler = mxUfHDC

        Case "ufGroupsModification"
            Dim mxUfHGM As mxUfCtrlEventsHandlerI
            Set mxUfHGM = New mxUfCtrlEventsHGrpsModification
            Set mxUfHGM.ParentMxUForm = Me
            Set cpCtrlEventsHandler = mxUfHGM
        
        Case "ufGroupsAssignment"
            Dim mxUfHGA As mxUfCtrlEventsHandlerI
            Set mxUfHGA = New mxUfCtrlEventsHGrpsAssignment
            Set mxUfHGA.ParentMxUForm = Me
            Set cpCtrlEventsHandler = mxUfHGA

        Case "ufShapesVisibility"
            Dim mxUfHSV As mxUfCtrlEventsHandlerI
            Set mxUfHSV = New mxUfCtrlEventsHShapesVisibility
            Set mxUfHSV.ParentMxUForm = Me
            Set cpCtrlEventsHandler = mxUfHSV

        Case "ufReloadShapesAttributes"
            Dim mxUfHRSA As mxUfCtrlEventsHandlerI
            Set mxUfHRSA = New mxUfCtrlEventsHReloadShpAttribs
            Set mxUfHRSA.ParentMxUForm = Me
            Set cpCtrlEventsHandler = mxUfHRSA
            
    End Select

    '---- CtrlEventsBridge : always instantiated (started lazily by userform)
    Set cpCtrlEventsBridge = New mxUfCtrlEventsBridge
    Set cpCtrlEventsBridge.ParentMxUForm = Me

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUForm.InstantiateUfCompanions", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Breaks the cycles the UForm is part of, so that it dies with its
'                   collection. RegisterControlAsMxControl wires every control dispatcher
'                   back to Me, and each dispatcher holds ParentMap : left in place, one
'                   registered control is enough to pin the whole map
'-- Prerequisites : none
'-- Invoked       : mxUForms>Clear, >Remove
'-- Args          : none
'----------------------------------------------------------
Public Sub ReleaseUForm()

Dim mxCtrl As mxUfCtrlEventsDispatcher

'---- Always : the map-ward links, on the wrapper and on every dispatcher
    If Not cpUserFormControls Is Nothing Then
        For Each mxCtrl In cpUserFormControls
            Set mxCtrl.ParentMap = Nothing
            Set mxCtrl.MapIDsHandler = Nothing
        Next
    End If

    Set cpMapIDsHandler = Nothing
    Set cpParentMap = Nothing
    Set cpParent = Nothing

End Sub

'----------------------------------------------------------
'-- Purpose       : Full teardown of the UForm graph : dispatchers, handler, bridge, tables
'-- Prerequisites : ReleaseControls must have run (sinks unhooked) and the form must be fully
'                   unloaded. Self-guarded on the first condition by cbAreControlsReleased
'-- Invoked       : mxUForms>Clear, >DrainUFormsToRelease
'-- Args          : none
'-- N.B           : Never call this from UserForm_Terminate. Tearing the graph down makes the
'                   wrapper itself die, which releases cpUserForm - and releasing the form
'                   while its window is being destroyed crashes Excel. That is precisely why
'                   the wrapper is parked by mxUForms>Remove and torn down later
'----------------------------------------------------------
Public Function ReleaseUFormGraph() As Boolean

    If Not cbAreControlsReleased Then
    '-- Declined, and permanently : nothing retries. A wrapper parked here keeps its handler,
    '   its bridge and their back-pointers alive - and it holds ParentMap, so a whole map
    '   stays pinned. Silent, this is invisible ; reported, it names itself
        #If mxDEBUG Then
        Debug.Print "!! ReleaseUFormGraph DECLINED for " & TypeName(cpUserForm) & _
                    " : ReleaseControls never ran, the wrapper stays parked"
        #End If
        Exit Function                               'sinks never unhooked : destroying would Unadvise dead controls
    End If                                          'returns False : declined. The caller must keep the wrapper
    
    Set cpUserFormControls = New Collection         'the dispatchers were unhooked and unwired in ReleaseControls
    Set cpCtrlEventsHandler = Nothing               'handler <-> mxUForm cycle
    Set cpCtrlEventsBridge = Nothing                'bridge  <-> mxUForm cycle
    Set cpCallerControlParentMxUForm = Nothing
    Set cpLoadedPages = Nothing
    Set cpLoadedControls = Nothing
    Set cpControlsTable = Nothing
    
    ReleaseUFormGraph = True

End Function

'----------------------------------------------------------
'-- Purpose       : Drops every MSForms reference the UForm graph holds, while the controls
'                   are still alive. Makes a later ReleaseUForm harmless
'-- Prerequisites : called from UserForm_QueryClose, before Unload destroys the controls
'-- Invoked       : 6 procedures in 6 modules : ufDataChoice (1), ufFormatting2 (1),
'                   ufGroupsModification (1), ufImportFormatting (1), ufReloadShapesAttributes (1),
'                   ufShapesVisibility (1)
'-- Args          : none
'----------------------------------------------------------
Public Sub ReleaseControls()

    On Error GoTo ErrH:

Dim mxCtrl          As mxUfCtrlEventsDispatcher
Dim bAllUnhooked    As Boolean

    If Not cpCtrlEventsBridge Is Nothing Then cpCtrlEventsBridge.EndControlEventsWatcher   'no-op when not running

    bAllUnhooked = True

    If Not cpUserFormControls Is Nothing Then
        For Each mxCtrl In cpUserFormControls
'---- Per-dispatcher tolerance : one failure must not leave the others hooked
            On Error Resume Next
            mxCtrl.ReleaseControls                 'unhooks the ten WithEvents sinks : the only thing that must happen here
            If Err.Number <> 0 Then bAllUnhooked = False: Err.Clear
            Set mxCtrl.ParentMxUForm = Nothing    'breaks the dispatcher <-> mxUForm cycle from the VBA side
            If Err.Number <> 0 Then bAllUnhooked = False: Err.Clear
            On Error GoTo ErrH:
        Next
    End If

'---- The flag authorises the later teardown : set only if every sink is provably unhooked.
'     Otherwise the wrapper is deliberately left leaking rather than risk a COM Unadvise on a
'     dead control. Debug.Assert makes the case visible in the IDE, no-op in the compiled add-in
    Debug.Assert bAllUnhooked
    cbAreControlsReleased = bAllUnhooked

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUForm.ReleaseControls", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Session cache of the shapes Z order : one pass of COM reads at first
'                   call, dictionary lookups afterwards (the order listboxes were paying
'                   one ZOrderPosition COM read per shape at every page init).
'                   The Z-order mutators keep their live reads and invalidate this cache
'-- Prerequisites : ParentMap bound
'-- Invoked       : Me>ReloadControlProperties ; mxUfCtrlEventsHFormatting2>InitOrderListBoxes
'-- Args          : sInstanceUID - the shape UID
'-- Returns       : the shape's ZOrderPosition
'----------------------------------------------------------
Public Function ShapeZOrder(ByVal sInstanceUID As String) As Long

    On Error GoTo ErrH:

    If cpZOrderSnapshot Is Nothing Then BuildZOrderSnapshot
    If Not cpZOrderSnapshot.Exists(sInstanceUID) Then
        '-- a shape born outside the invalidation net : reseed once, then fail loud
        BuildZOrderSnapshot
        If Not cpZOrderSnapshot.Exists(sInstanceUID) Then _
            Err.Raise 9, "mxUForm.ShapeZOrder", "Shape UID not in the Z-order snapshot : " & sInstanceUID
    End If
    ShapeZOrder = cpZOrderSnapshot(sInstanceUID)

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUForm.ShapeZOrder", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : (Re)builds the Z-order snapshot in one pass.
'-- Invoked       : Me>ShapeZOrder
'----------------------------------------------------------
Private Sub BuildZOrderSnapshot()

    On Error GoTo ErrH:

Dim vMpShp As Variant

    Set cpZOrderSnapshot = New gpcDictionary
    For Each vMpShp In Me.ParentMap.MapShapes
        cpZOrderSnapshot(vMpShp.InstanceUID) = vMpShp.BuiltInShapeObj.ZOrderPosition
    Next vMpShp

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxUForm.BuildZOrderSnapshot", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Drops the Z-order snapshot (rebuilt at next read).
'-- Invoked       : mxUfCtrlEventsHFormatting2>GObjDel, >GObjIns, >GObjRep, >ShapeUp, >ShpDown,
'                   >ShpOrdr_AfterDragAndDrop
'----------------------------------------------------------
Public Sub InvalidateZOrderSnapshot()
    Set cpZOrderSnapshot = Nothing
End Sub


'----------------------------------------------------------
' Events (Class)
'----------------------------------------------------------

Private Sub Class_Initialize()
    
    #If mxDEBUG Then
    plUFormInstances = plUFormInstances + 1
    #End If
    
    Set cpLoadedPages = New gpcDictionary
    Set cpLoadedControls = New gpcDictionary
    Set cpControlsTable = New gpcTable
    With cpControlsTable 'N.B:table constants
        .AddNewList "ParentControlName"
        .AddNewList "ControlValue"
        .AddNewList "ControlVisible"
        .AddNewList "ControlEnabled"
    End With
    
End Sub

Private Sub Class_Terminate()
    #If mxDEBUG Then
    plUFormInstances = plUFormInstances - 1
    #End If
End Sub
