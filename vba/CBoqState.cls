VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "CBoqState"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

Public CurrentGroup As String
Public CurrentSubGroup As String
Public LastPosTitle As String
Public LastRateCode As String
Public GroupUsed As Boolean
Public LastRateFamily As String
Public LastRatePrefix As String
Public LastRateChapter As String
Public LastRateGroup As String
Public CurrentItemLines As Collection
Public InItem As Boolean
Public SeenRateInItem As Boolean
Public InTableBody As Boolean
Public IsPzIfKit As Boolean

Private Sub Class_Initialize()
    Set CurrentItemLines = New Collection
End Sub

Public Sub ResetItem()
    InItem = False
    SeenRateInItem = False
    Set CurrentItemLines = New Collection
End Sub
