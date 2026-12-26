VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "mxDataSeriesLabels"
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
' Class name    : mxDataSeriesLabels
' Hierarchy     : ThisWorkbook > mxMaps > mxMap > mxDataShapes > mxDataShape > mxDataChart > mxDataSeriesLabels
' Purpose       : Collection of mxDataSeriesLabel objects (the data labels of a chart)
' Depends on    : mxDataChart, mxDataSeriesLabel, mxMap, mxMapIDsHandler, gpcTable
'
'------------------------------------------------------------------------------


'--------------------------------------
' Properties
'--------------------------------------
' Count                                 Long                                Read-Only   : labels count
' NewEnum                               IUnknown                            Read-Only   : enumerator for For Each (hidden member)
' Item                                  mxDataSeriesLabel                   Read-Only   : by index or InstanceUID (default member)
' Parent                                mxDataChart                         Read-Write  : write-once ; parent chart
' ParentMap                             mxMap                               Read-Write  : also wires MapIDsHandler
' MapIDsHandler                         mxMapIDsHandler                     Read-Only   : set through ParentMap
'--------------------------------------

'--------------------------------------
' Methods
'--------------------------------------
' Public  AddDSLabel                    (ByRef oLbl As DataLabel, _
'                                        ByVal sLblUID As String) As mxDataSeriesLabel  : creates and registers one label
' Public  RenameLabels                  (ByVal dctOldToNew As gpcDictionary)            : renames a set of labels : UID and collection key
' Public  Remove                        (ByVal vIndexOrInstanceUID As Variant)          : removes one label from the collection
' Public  Clear                         ()                                              : empties the collection
' Public  Exists                        (ByVal sKey As String) As Boolean               : True when the key is registered
' Public  LoadDSeriesLabels             ()                                              : rebuilds the collection from the chart series
'--------------------------------------

Option Explicit

' Class instance variable
Private ciDataSeriesLabels              As Collection

' Class properties variables
Private cpParent                        As mxDataChart
Private cpParentMap                     As mxMap
Private cpMapIDsHandler                 As mxMapIDsHandler


'----------------------------------------------------------
' Properties
'----------------------------------------------------------

Public Property Get NewEnum() As IUnknown
Attribute NewEnum.VB_UserMemId = -4
   Set NewEnum = ciDataSeriesLabels.[_NewEnum]
End Property

''''''''''''''
' Count
''''''''''''''
Public Property Get Count() As Long
    Count = ciDataSeriesLabels.Count
End Property

''''''''''''''
' Item
''''''''''''''
Public Property Get Item(ByVal vIndexOrInstanceUID As Variant) As mxDataSeriesLabel
Attribute Item.VB_UserMemId = 0
    Set Item = ciDataSeriesLabels.Item(vIndexOrInstanceUID)
End Property

''''''''''''''
' Parent
''''''''''''''
Public Property Set Parent(ByVal mxParent As mxDataChart)
    If (cpParent Is Nothing) Or (mxParent Is Nothing) Then Set cpParent = mxParent
End Property

Public Property Get Parent() As mxDataChart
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



'----------------------------------------------------------
' Methods
'----------------------------------------------------------

'----------------------------------------------------------
'-- Purpose       : Creates one mxDataSeriesLabel and registers it : from the built-in
'                   DataLabel when the shape is visible, else rebuilt from the backup table
'-- Prerequisites : Me>Parent>Parent (data shape) is set
'-- Invoked       : Me>LoadDSeriesLabels ; mxDataChart>SetSeriesDataLabelsVisible
'-- Args          : oLbl = the built-in DataLabel ; sLblUID = the label UID
'-- Returns       : the new mxDataSeriesLabel
'----------------------------------------------------------
Public Function AddDSLabel(ByRef oLbl As DataLabel, ByVal sLblUID As String) As mxDataSeriesLabel
       
    On Error GoTo ErrH:

Dim mxDSLabel   As mxDataSeriesLabel
Dim gpcTbl      As gpcTable
Dim sNbrFrmt    As String

    Set mxDSLabel = New mxDataSeriesLabel
    Set gpcTbl = Me.ParentMap.MapShapes.MapShapesAttributesTable
    
'---- Tests if oLbl can be used to instantiate DSLabel properties
'     oLbl can exist but be hidden, in which case trying to access its properties casts an error
    On Error Resume Next
    sNbrFrmt = oLbl.NumberFormat
    Err.Clear: On Error GoTo ErrH:
   
    
    If Me.Parent.Parent.BuiltInShapeObj.Visible And sNbrFrmt <> vbNullString Then
        
        With mxDSLabel
            Set .Parent = Me
            Set .ParentMap = Me.ParentMap
            .InstanceUID = sLblUID
            Set .BuiltInObject = oLbl
            .Visible = True
            .Position = .BuiltInObject.Position
            .FillVisible = .BuiltInObject.Fill.Visible
            .FillColor = .BuiltInObject.Fill.ForeColor.RGB
            .FontColor = .BuiltInObject.Font.Color
            .FontSize = .BuiltInObject.Font.Size
            .LineColor = .BuiltInObject.Format.Line.ForeColor.RGB
            .LineVisible = .BuiltInObject.Format.Line.Visible
            .BuiltInObject.AutoText = True
            .AutoText = .BuiltInObject.AutoText
            .BuiltInObject.Separator = "" & Chr(13) & ""
            .Separator = .BuiltInObject.Separator
            .BuiltInObject.Format.TextFrame2.WordWrap = False
            .WordWrap = .BuiltInObject.Format.TextFrame2.WordWrap
            .NumberFormat = .BuiltInObject.NumberFormat
            .ShowBubbleSize = .BuiltInObject.ShowBubbleSize
            .ShowCategoryName = .BuiltInObject.ShowCategoryName
            .ShowLegendKey = .BuiltInObject.ShowLegendKey
            If Me.MapIDsHandler.IsMxChartType(.InstanceUID, pePie) Then
                .ShowPercentage = .BuiltInObject.ShowPercentage
            Else
                .ShowPercentage = False
            End If
            .ShowSeriesName = .BuiltInObject.ShowSeriesName
            .ShowValue = .BuiltInObject.ShowValue
            .DigitsCount = gpcTbl(peTBL_MSHPATTS_DIGITSCOUNT, .InstanceUID)
            If Not Me.MapIDsHandler.IsMxChartType(.InstanceUID, pePie) Then _
                .NumberFormatInPercent = gpcTbl(peTBL_MSHPATTS_SHOWPERCENTAGE, .InstanceUID)
        End With
    
    Else
            
        With mxDSLabel
            Set .Parent = Me
            Set .ParentMap = Me.ParentMap
            .InstanceUID = sLblUID
            .Visible = True
            .Position = gpcTbl(peTBL_MSHPATTS_POSITION, .InstanceUID)
            .FillVisible = gpcTbl(peTBL_MSHPATTS_FILLVISIBLE, .InstanceUID)
            .FillColor = gpcTbl(peTBL_MSHPATTS_FILLCOLOR, .InstanceUID)
            .FillTransparency = gpcTbl(peTBL_MSHPATTS_FILLTRANSPARENCY, .InstanceUID)
            .FontColor = gpcTbl(peTBL_MSHPATTS_FONTCOLOR, .InstanceUID)
            .FontSize = gpcTbl(peTBL_MSHPATTS_FONTSIZE, .InstanceUID)
            .LineColor = gpcTbl(peTBL_MSHPATTS_LINECOLOR, .InstanceUID)
            .LineTransparency = gpcTbl(peTBL_MSHPATTS_LINETRANSPARENCY, .InstanceUID)
            .LineVisible = gpcTbl(peTBL_MSHPATTS_LINEVISIBLE, .InstanceUID)
            '.BuiltInObject.AutoText = True
            .AutoText = True '.BuiltInObject.AutoText
            '.BuiltInObject.Separator = "" & Chr(13) & ""
            .Separator = "" & Chr(13) & "" '.BuiltInObject.Separator
            '.BuiltInObject.Format.TextFrame2.WordWrap = False
            .WordWrap = False '.BuiltInObject.Format.TextFrame2.WordWrap
            .NumberFormat = gpcTbl(peTBL_MSHPATTS_NUMBERFORMAT, .InstanceUID)
            .ShowBubbleSize = gpcTbl(peTBL_MSHPATTS_SHOWBUBBLESIZE, .InstanceUID)
            .ShowCategoryName = gpcTbl(peTBL_MSHPATTS_SHOWCATEGORYNAME, .InstanceUID)
            .ShowLegendKey = gpcTbl(peTBL_MSHPATTS_SHOWLEGENDKEY, .InstanceUID)
            If Me.MapIDsHandler.IsMxChartType(.InstanceUID, pePie) Then
                .ShowPercentage = gpcTbl(peTBL_MSHPATTS_SHOWPERCENTAGE, .InstanceUID)
            Else
                .ShowPercentage = False
            End If
            .ShowSeriesName = gpcTbl(peTBL_MSHPATTS_SHOWSERIESNAME, .InstanceUID)
            .ShowValue = gpcTbl(peTBL_MSHPATTS_SHOWVALUE, .InstanceUID)
            .DigitsCount = gpcTbl(peTBL_MSHPATTS_DIGITSCOUNT, .InstanceUID)
            If Not Me.MapIDsHandler.IsMxChartType(.InstanceUID, pePie) Then _
                .NumberFormatInPercent = gpcTbl(peTBL_MSHPATTS_SHOWPERCENTAGE, .InstanceUID)
            'N.B: must be set last, in order to avoid errors when setting other mxDSLabel attributes
            Set .BuiltInObject = oLbl
        End With

    End If
    
    ciDataSeriesLabels.Add mxDSLabel, mxDSLabel.InstanceUID

    Set AddDSLabel = mxDSLabel
    
    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataSeriesLabels.AddDSLabel", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Renames a set of this chart's labels : UID and collection key - the collection is
'                   rebuilt once, in its order
'-- Prerequisites : dctOldToNew maps label UIDs (its keys) to new ones (its items) ; it may hold other
'                   charts' labels, which are ignored
'-- Invoked       : mxSectorsGroups>RenameSectorLevelObjects
'-- Args          : dctOldToNew - old label UID -> new label UID
'-- N.B           : a label is named after its series (series name & "_" & n) and looked up so by every
'                   formatting procedure (mxDataChart, sLblID = sSeriesID & "_" & i) : when the series is
'                   renamed (mxDataSeriesCollection>RenameSeriesSet), its labels must follow, or every lookup raises
'----------------------------------------------------------
Public Sub RenameLabels(ByVal dctOldToNew As gpcDictionary)

    On Error GoTo ErrH:

Dim cRenamed    As Collection
Dim mxDSLabel   As mxDataSeriesLabel

    If dctOldToNew.Count = 0 Then Exit Sub

    Set cRenamed = New Collection
    For Each mxDSLabel In ciDataSeriesLabels
        If dctOldToNew.Exists(mxDSLabel.InstanceUID) Then mxDSLabel.InstanceUID = dctOldToNew.Item(mxDSLabel.InstanceUID)
        cRenamed.Add mxDSLabel, mxDSLabel.InstanceUID
    Next mxDSLabel
    Set ciDataSeriesLabels = cRenamed

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataSeriesLabels.RenameLabels", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Unparents and removes one label from the collection
'-- Prerequisites : the label exists (fail-loud otherwise)
'-- Invoked       : none (collection protocol, no live caller)
'-- Args          : vIndexOrInstanceUID = index or key of the label
'----------------------------------------------------------
Public Sub Remove(ByVal vIndexOrInstanceUID As Variant)
    
    On Error GoTo ErrH:
    
    Set Item(vIndexOrInstanceUID).Parent = Nothing
    Set Item(vIndexOrInstanceUID).ParentMap = Nothing   'aligned on Clear : Parent alone leaves the map pinned
    ciDataSeriesLabels.Remove vIndexOrInstanceUID
        
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataSeriesLabels.Remove", Err.Description, Erl
    
End Sub

'----------------------------------------------------------
'-- Purpose       : Unparents every label and resets the collection
'-- Prerequisites : none
'-- Invoked       : mxDataChart>ReleaseChart ; mxDataShapes>ModifyDataShapesChartType
'-- Args          : none
'----------------------------------------------------------
Public Sub Clear()
   
    On Error GoTo ErrH:
   
Dim mxDataSeriesLabel As mxDataSeriesLabel
    
    For Each mxDataSeriesLabel In ciDataSeriesLabels
        Set mxDataSeriesLabel.Parent = Nothing
        Set mxDataSeriesLabel.ParentMap = Nothing
    Next
    Set ciDataSeriesLabels = New Collection
    
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataSeriesLabels.Clear", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : True when a label with that key is registered (tolerant lookup)
'-- Prerequisites : none
'-- Invoked       : Me>LoadDSeriesLabels ; mxDataChart>RefreshSeriesDataLabelsCaption,
'                   >SetSeriesDataLabelsVisible
'-- Args          : sKey = the label key
'-- Returns       : Boolean
'----------------------------------------------------------
Public Function Exists(ByVal sKey As String) As Boolean

    On Error GoTo ErrH:

Dim v As Object

    On Error Resume Next
    Set v = Me.Item(sKey)
    On Error GoTo ErrH:
    If Not v Is Nothing Then Exists = True

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataSeriesLabels.Exists", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Rebuilds the labels collection from the chart's series : one label per
'                   built-in DataLabel, or reloaded from the backup when the series has none
'-- Prerequisites : Me>Parent>Chart holds the series
'-- Invoked       : mxDataShapes>Load
'-- Args          : none
'----------------------------------------------------------
Public Sub LoadDSeriesLabels()

    On Error GoTo ErrH:

Dim oSrs        As Series
Dim mxDSLabel   As mxDataSeriesLabel
Dim i           As Long, j As Long

    With Me.Parent
    For i = 1 To .Chart.FullSeriesCollection.Count
        Set oSrs = .Chart.FullSeriesCollection(i)
        '- Case series has labels : labels attributes are set in procedure AddDSLabel according to built-in DataLabels settings
        If oSrs.HasDataLabels Then
            For j = 1 To oSrs.DataLabels.Count
                Me.AddDSLabel oSrs.DataLabels(j), oSrs.Name & "_" & j
            Next
        Else
        '- Case series has no labels : labels attributes are reloaded
            If Not Me.Exists(oSrs.Name) Then
                For j = LBound(oSrs.Values) To UBound(oSrs.Values)
                Set mxDSLabel = New mxDataSeriesLabel
                Set mxDSLabel.Parent = Me
                Set mxDSLabel.ParentMap = Me.ParentMap
                mxDSLabel.InstanceUID = oSrs.Name & "_" & j
                mxDSLabel.Visible = True
                ciDataSeriesLabels.Add mxDSLabel, mxDSLabel.InstanceUID
                Next j
            End If
            Me.Item(mxDSLabel.InstanceUID).ReloadDLabelTextAndFormatting
        End If
        If oSrs.HasDataLabels Then .RefreshSeriesDataLabelsCaption oSrs.Name
    Next
    End With

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataSeriesLabels.LoadDSeriesLabels", Err.Description, Erl

End Sub


'----------------------------------------------------------
' Events (Class)
'----------------------------------------------------------
Private Sub Class_Initialize()
   #If mxDEBUG Then
   plDataSeriesLabelsCollInstances = plDataSeriesLabelsCollInstances + 1
   #End If
   Set ciDataSeriesLabels = New Collection
End Sub

Private Sub Class_Terminate()
    #If mxDEBUG Then
    plDataSeriesLabelsCollInstances = plDataSeriesLabelsCollInstances - 1
    #End If
End Sub
