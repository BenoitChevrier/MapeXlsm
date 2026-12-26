VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "mxDataShapeTypeToken"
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
' Class name    : mxDataShapeTypeToken
' Hierarchy     : ThisWorkbook > mxMaps > mxMap > mxDataShapeTypes > mxDataShapeType > mxDataShapeTypeToken
' Purpose       : One token of a data-shape type (a data column and its rendering attributes)
' Depends on    : mxDataShapeType, mxMap, mxMapIDsHandler
'
'------------------------------------------------------------------------------


'--------------------------------------
' Properties
'--------------------------------------
' Parent                                mxDataShapeType                     Read-Write  : write-once ; parent type
' ParentMap                             mxMap                               Read-Write  : also wires MapIDsHandler
' MapIDsHandler                         mxMapIDsHandler                     Read-Only   : set through ParentMap
' TypeID                                String                              Read-Write  : the token's DataShapeType ID
' TokenID                               String                              Read-Write  : token ID
' SerialID                              String                              Read-Write  : serial ID of the token
' SerialNumber                          String                              Read-Write  : serial number of the token
' DataLabel                             String                              Read-Write  : label of the data represented
' DataColumnIndexInSource               Integer                             Read-Write  : column index in the data source sheet
' IsUsedForCalculations                 Boolean                             Read-Write  : is the token used in the data set
' IsNew                                 Boolean                             Read-Write  : is the token new since the last choice
' ShapeType                             Variant                             Read-Write  : Excel shape type of the token
' MapObjectType                         peIDS_MAPOBJ_OBJTYPES               Read-Write  : map object type of the token
'--------------------------------------

Option Explicit

'---- Classe properties variables
Private cpParent                        As mxDataShapeType
Private cpParentMap                     As mxMap
Private cpMapIDsHandler                 As mxMapIDsHandler
Private cpTypeID                        As String
Private cpTokenID                       As String
Private cpSerialID                      As String
Private cpSerialNumber                  As String
Private cpDataLabel                     As String
Private cpDataColumnIndexInSource       As Integer
Private cpIsUsedForCalculations         As Boolean
Private cpIsNew                         As Boolean
Private cpShapeType                     As Variant
Private cpMapObjectType                 As peIDS_MAPOBJ_OBJTYPES


'----------------------------------------------------------
' Properties
'----------------------------------------------------------

''''''''''''''
' Parent
''''''''''''''
Public Property Set Parent(mxParent As mxDataShapeType)
    If (cpParent Is Nothing) Or (mxParent Is Nothing) Then Set cpParent = mxParent
End Property

Public Property Get Parent() As mxDataShapeType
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
' TokenID
''''''''''''''
Public Property Let TokenID(ByVal sTokenID As String)
    cpTokenID = sTokenID
End Property

Public Property Get TokenID() As String
    TokenID = cpTokenID
End Property

''''''''''''''
' TypeID
''''''''''''''
Public Property Let TypeID(ByVal sTypeID As String)
    cpTypeID = sTypeID
End Property

Public Property Get TypeID() As String
    TypeID = cpTypeID
End Property

''''''''''''''
' SerialID
''''''''''''''
Public Property Let SerialID(ByVal sSerialID As String)
      cpSerialID = sSerialID
End Property

Public Property Get SerialID() As String
    SerialID = cpSerialID
End Property

''''''''''''''
' SerialNumber
''''''''''''''
Public Property Let SerialNumber(ByVal sSerialNumber As String)
      cpSerialNumber = sSerialNumber
End Property

Public Property Get SerialNumber() As String
    SerialNumber = cpSerialNumber
End Property

''''''''''''''
' DataLabel
''''''''''''''
Public Property Let DataLabel(ByVal sDataLabel As String)
      cpDataLabel = sDataLabel
End Property

Public Property Get DataLabel() As String
    DataLabel = cpDataLabel
End Property

''''''''''''''
' DataColumnIndexInSource
''''''''''''''
Public Property Let DataColumnIndexInSource(ByVal iDataColumnIndexInSource As Integer)
      cpDataColumnIndexInSource = iDataColumnIndexInSource
End Property

Public Property Get DataColumnIndexInSource() As Integer
    DataColumnIndexInSource = cpDataColumnIndexInSource
End Property

''''''''''''''
' ShapeType
''''''''''''''
Public Property Let ShapeType(ByVal vShapeType As Variant)
      cpShapeType = vShapeType
End Property

Public Property Get ShapeType() As Variant
    ShapeType = cpShapeType
End Property

''''''''''''''
' IsUsedForCalculations
''''''''''''''
Public Property Let IsUsedForCalculations(ByVal bIsUsedForCalculations As Boolean)
      cpIsUsedForCalculations = bIsUsedForCalculations
End Property

Public Property Get IsUsedForCalculations() As Boolean
    IsUsedForCalculations = cpIsUsedForCalculations
End Property

''''''''''''''
' IsNew
''''''''''''''
Public Property Let IsNew(ByVal bIsNew As Boolean)
      cpIsNew = bIsNew
End Property

Public Property Get IsNew() As Boolean
    IsNew = cpIsNew
End Property

''''''''''''''
' MapObjectType
''''''''''''''
Public Property Let MapObjectType(ByVal eMapObjectType As peIDS_MAPOBJ_OBJTYPES)
      cpMapObjectType = eMapObjectType
End Property

Public Property Get MapObjectType() As peIDS_MAPOBJ_OBJTYPES
    MapObjectType = cpMapObjectType
End Property


'----------------------------------------------------------
' Events (Class)
'----------------------------------------------------------
Private Sub Class_Initialize()
    #If mxDEBUG Then
    plDataShapeTypeTokenInstances = plDataShapeTypeTokenInstances + 1
    #End If
End Sub

Private Sub Class_Terminate()
    #If mxDEBUG Then
    plDataShapeTypeTokenInstances = plDataShapeTypeTokenInstances - 1
    #End If
End Sub
