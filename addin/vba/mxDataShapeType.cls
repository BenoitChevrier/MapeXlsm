VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "mxDataShapeType"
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
' Class name    : mxDataShapeType
' Hierarchy     : ThisWorkbook > mxMaps > mxMap > mxDataShapeTypes > mxDataShapeType
' Purpose       : One type of data shape and its tokens
' Depends on    : mxDataShapeTypes, mxMap, mxMapIDsHandler, mxDataShapeTypeToken, mxData
'
'------------------------------------------------------------------------------


'--------------------------------------
' Properties
'--------------------------------------
' Parent                                mxDataShapeTypes                    Read-Write  : write-once ; parent collection
' ParentMap                             mxMap                               Read-Write  : also wires MapIDsHandler
' MapIDsHandler                         mxMapIDsHandler                     Read-Only   : set through ParentMap
' InstanceUID                           String                              Read-Write  : DataShapeType ID
' DType                                 String                              Read-Write  : the data type
' BuiltInShapeType                      Variant                             Read-Write  : Excel chart type or textbox / autoshape
' Tokens                                Collection                          Read-Only   : the type's tokens
' IsDrawable                            Boolean                             Read-Write  : should the type's tokens be drawn
' IsNew                                 Boolean                             Read-Write  : is the type new since the last choice
' TokenMinValue                         Double                              Read-Write  : minimum value across the type's tokens
' TokenMaxValue                         Double                              Read-Write  : maximum value across the type's tokens
'--------------------------------------

'--------------------------------------
' Methods
'--------------------------------------
' Public  AddToken                      (ByRef sTokenID As Variant) _
'                                         As mxDataShapeTypeToken                       : adds a token to the type
' Public  RemoveToken                   (ByVal vIndexOrInstanceUID As Variant)          : removes a token from the type
' Private TokenExists                   (ByVal sTokenID As String) As Boolean           : True when the token exists
' Public  GetContainerTokenID           () As String                                    : the container token ID of the type
' Public  CalcMaxValueForType           ()                                              : computes the type's maximum value
' Public  CalcMinValueForType           ()                                              : computes the type's minimum value
' Public  ReleaseType                   ()                                              : breaks the cycles the type is part of, so that it dies with its collection
'--------------------------------------

Option Explicit

' Properties variables
Private cpParent                        As mxDataShapeTypes
Private cpParentMap                     As mxMap
Private cpMapIDsHandler                 As mxMapIDsHandler
Private cpInstanceUID                   As String
Private cpDType                         As String
Private cpBuiltInShapeType              As Variant
Private cpTokens                        As Collection
Private cpIsDrawable                    As Boolean
Private cpIsNew                         As Boolean
Private cpTokenMinValue                 As Double
Private cpTokenMaxValue                 As Double



'----------------------------------------------------------
' Properties
'----------------------------------------------------------

''''''''''''''
' Parent
''''''''''''''
Public Property Set Parent(mxParent As mxDataShapeTypes)
    If (cpParent Is Nothing) Or (mxParent Is Nothing) Then Set cpParent = mxParent
End Property

Public Property Get Parent() As mxDataShapeTypes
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
' InstanceUID
''''''''''''''
Public Property Let InstanceUID(sDShpTypeID As String)
    cpInstanceUID = sDShpTypeID
End Property

Public Property Get InstanceUID() As String
    InstanceUID = cpInstanceUID
End Property

''''''''''''''
' DType
''''''''''''''
Public Property Let DType(sDShpTypeType As String)
    cpDType = sDShpTypeType
End Property

Public Property Get DType() As String
    DType = cpDType
End Property

''''''''''''''
' BuiltInShapeType
''''''''''''''
Public Property Let BuiltInShapeType(vBuiltInShapeType As Variant)
    cpBuiltInShapeType = vBuiltInShapeType
End Property

Public Property Get BuiltInShapeType() As Variant
    BuiltInShapeType = cpBuiltInShapeType
End Property

''''''''''''''
' Tokens
''''''''''''''
Public Property Get Tokens() As Collection
    Set Tokens = cpTokens
End Property

''''''''''''''
' IsDrawable
''''''''''''''
Public Property Let IsDrawable(bDShpTypeIsDrawable As Boolean)
    cpIsDrawable = bDShpTypeIsDrawable
End Property

Public Property Get IsDrawable() As Boolean
    IsDrawable = cpIsDrawable
End Property

''''''''''''''
' IsNew
''''''''''''''
Public Property Let IsNew(bDShpTypeIsNew As Boolean)
    cpIsNew = bDShpTypeIsNew
End Property

Public Property Get IsNew() As Boolean
    IsNew = cpIsNew
End Property

''''''''''''''
' TokenMinValue
''''''''''''''
Public Property Let TokenMinValue(ByVal dblTokenMinValue As Double)
    cpTokenMinValue = dblTokenMinValue
End Property

Public Property Get TokenMinValue() As Double
    TokenMinValue = cpTokenMinValue
End Property

''''''''''''''
' TokenMaxValue
''''''''''''''
Public Property Let TokenMaxValue(ByVal dblTokenMaxValue As Double)
    cpTokenMaxValue = dblTokenMaxValue
End Property

Public Property Get TokenMaxValue() As Double
    TokenMaxValue = cpTokenMaxValue
End Property


'----------------------------------------------------------
' Methods
'----------------------------------------------------------

'----------------------------------------------------------
'-- Purpose       : Breaks the cycles the type is part of, so that it dies with its
'                   collection. AddToken wires every token back to Me, and each token holds
'                   ParentMap : left in place, one token is enough to pin the whole map
'-- Prerequisites : none
'-- Invoked       : mxDataShapeTypes>Clear, >Remove
'-- Args          : none
'----------------------------------------------------------
Public Sub ReleaseType()

Dim mxDShpTypeToken As mxDataShapeTypeToken

    If Not cpTokens Is Nothing Then
        For Each mxDShpTypeToken In cpTokens
            Set mxDShpTypeToken.Parent = Nothing        'type <-> token cycle wired in AddToken
            Set mxDShpTypeToken.ParentMap = Nothing
        Next
        Set cpTokens = New Collection
    End If

    Set cpParentMap = Nothing
    Set cpMapIDsHandler = Nothing
    Set cpParent = Nothing

End Sub

'----------------------------------------------------------
'-- Purpose       : Adds a token to the type's Tokens collection and sets its TokenID
'-- Prerequisites : none
'-- Invoked       : mxDataShapes>ModifyDataShapesChartType ;
'                   mxDataShapeTypes>InitDTypesAndDTypeTokens, >Load
'-- Args          : sTokenID = the token ID
'-- Returns       : the new mxDataShapeTypeToken
'----------------------------------------------------------
Public Function AddToken(ByRef sTokenID As Variant) As mxDataShapeTypeToken

    On Error GoTo ErrH:
    
Dim mxDShpTypeToken As mxDataShapeTypeToken

    If Not TokenExists(sTokenID) Then
        Set mxDShpTypeToken = New mxDataShapeTypeToken
        Me.Tokens.Add mxDShpTypeToken, sTokenID
        Me.Tokens(sTokenID).TokenID = sTokenID
        Set Me.Tokens(sTokenID).Parent = Me
    End If

    Set AddToken = mxDShpTypeToken
    
    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataShapeType.AddToken", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Removes a token from the type's Tokens collection
'-- Prerequisites : existing token
'-- Invoked       : none (no live caller)
'-- Args          : vIndexOrInstanceUID = index or key of the token
'----------------------------------------------------------
Public Sub RemoveToken(ByVal vIndexOrInstanceUID As Variant)

    On Error GoTo ErrH:

    Me.Tokens.Remove vIndexOrInstanceUID
    
    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataShapeType.RemoveToken", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : True when a token with that ID already exists in the type
'-- Prerequisites : none
'-- Invoked       : Me>AddToken
'-- Args          : sTokenID = the token ID to test
'-- Returns       : True / False
'----------------------------------------------------------
Private Function TokenExists(ByVal sTokenID As String) As Boolean

    On Error GoTo ErrH:

Dim mxDShpTypeToken As mxDataShapeTypeToken
    
    On Error Resume Next
    Set mxDShpTypeToken = Me.Tokens(sTokenID)
    On Error GoTo ErrH:
    If Not mxDShpTypeToken Is Nothing Then TokenExists = True
    
    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataShapeType.TokenExists", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Returns the ID of the container token of the type (if any)
'-- Prerequisites : none
'-- Invoked       : mxDataShapes>ModifyDataShapes
'-- Args          : none
'-- Returns       : the container token ID
'----------------------------------------------------------
Public Function GetContainerTokenID() As String

    On Error GoTo ErrH:

Dim mxToken As mxDataShapeTypeToken

    For Each mxToken In Me.Tokens
        If mxToken.MapObjectType = peContainerObjType Then
            GetContainerTokenID = mxToken.TokenID
            Exit For
        End If
    Next

    Exit Function

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataShapeType.GetContainerTokenID", Err.Description, Erl

End Function

'----------------------------------------------------------
'-- Purpose       : Computes the type's maximum value across all its tokens' data lists
'-- Prerequisites : Me>ParentMap>Data is loaded
'-- Invoked       : mxDataChart>AddSeriesToModifiedChart, >AddSeriesToNewChart,
'                   >ModifySeriesFormula, >SetChartDefaultFormatting ;
'                   mxLegendShapes>ComputeGraduatedInputs, >ComputeGraduatedUnifiedInputs ;
'                   mxSectorsGroups>RecalculateGroupValuesOfType ; mxMap>ApplyDataToMap
'-- Args          : none
'----------------------------------------------------------
Public Sub CalcMaxValueForType()

    On Error GoTo ErrH:

Dim mxDShpTypeToken As mxDataShapeTypeToken
Dim mxDta           As mxData
Dim sListID         As String
Dim lMaxValueInList As Double

    Set mxDta = Me.ParentMap.Data

    Me.TokenMaxValue = -1E+264 'N.B: constant. This constant is arbitrary low but could be not as low as needed

    For Each mxDShpTypeToken In Me.Tokens
        sListID = mxDShpTypeToken.TokenID
        If mxDta.ContainsList(sListID) Then
            lMaxValueInList = mxDta.MaxValueInList(sListID)
            If lMaxValueInList > Me.TokenMaxValue Then Me.TokenMaxValue = lMaxValueInList
        End If
    Next

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataShapeType.CalcMaxValueForType", Err.Description, Erl

End Sub

'----------------------------------------------------------
'-- Purpose       : Computes the type's minimum value across all its tokens' data lists
'-- Prerequisites : Me>ParentMap>Data is loaded
'-- Invoked       : mxDataChart>SetChartDefaultFormatting ; mxSectorsGroups>RecalculateGroupValuesOfType
'                   mxLegendShapes>ComputeGraduatedUnifiedInputs
'-- Args          : none
'----------------------------------------------------------
Public Sub CalcMinValueForType()

    On Error GoTo ErrH:

Dim mxDShpTypeToken As mxDataShapeTypeToken
Dim mxDta           As mxData
Dim sListID         As String
Dim lMinValueInList As Double

    Set mxDta = Me.ParentMap.Data

    Me.TokenMinValue = 1E+264 'N.B: constant. This constant is arbitrarily high but could be not as high as needed

    For Each mxDShpTypeToken In Me.Tokens
        sListID = mxDShpTypeToken.TokenID
        If mxDta.ContainsList(sListID) Then
            lMinValueInList = mxDta.MinValueInList(sListID)
            If lMinValueInList < Me.TokenMinValue Then Me.TokenMinValue = lMinValueInList
        End If
    Next

    Exit Sub

ErrH:
    fmodErrors_RaiseError Err.Number, Err.Source, "mxDataShapeType.CalcMinValueForType", Err.Description, Erl

End Sub


'----------------------------------------------------------
' Events (Class)
'----------------------------------------------------------

Private Sub Class_Initialize()
   #If mxDEBUG Then
   plDataShapeTypeInstances = plDataShapeTypeInstances + 1
   #End If
   Set cpTokens = New Collection
End Sub

Private Sub Class_Terminate()
    #If mxDEBUG Then
    plDataShapeTypeInstances = plDataShapeTypeInstances - 1
    #End If
End Sub
