VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "SaveProgress"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Option Explicit

'What modSave tells while it works (WORKPLAN T2.2): the window that shows it handles the event and may set Cancel.

Public Event Progress(ByVal Done As Currency, ByVal Total As Currency, ByVal Text As String, Cancel As Boolean)

Private m_Cancelled As Boolean

'False once the user has cancelled.
Public Function Report(ByVal Done As Currency, ByVal Total As Currency, ByVal Text As String) As Boolean
  If Not m_Cancelled Then RaiseEvent Progress(Done, Total, Text, m_Cancelled)
  Report = (Not m_Cancelled)
End Function

Public Property Get Cancelled() As Boolean
  Cancelled = m_Cancelled
End Property
