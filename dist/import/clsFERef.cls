VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsFERef"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'==============================================================================
' clsFERef - one reference found by the Formula Explorer.
'
' Kind values:
'   Cell, Range, Spill, Name, Table   - resolved; Target is set
'   Dependent                         - a cell that refers to the explored cell
'   External  - points into a workbook that is not open
'   3-D       - spans several sheets (Sheet1:Sheet5!A1)
'   Broken    - #REF!
'   Unresolved, Info
'==============================================================================
Option Explicit

Public Label As String      ' the reference as written in the formula
Public kind As String
Public target As Range      ' Nothing when the reference cannot be resolved
Public Note As String       ' extra detail (name definition, reason unresolved...)
