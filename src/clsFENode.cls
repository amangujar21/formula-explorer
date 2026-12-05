VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsFENode"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'==============================================================================
' clsFENode - one row of the Explore Formula tree.
'==============================================================================
Option Explicit

Public Label As String          ' Component column (function name or formula piece)
Public Piece As String          ' the formula text this node stands for
Public ValueText As String      ' Value column
Public AddressText As String    ' Range Address column
Public Target As Range          ' range selected in the sheet / drilled into (may be Nothing)
Public Formula As String        ' formula shown in the formula box while this node is selected
Public HiStart As Long          ' highlighted part of Formula (0-based start, length)
Public HiLen As Long
Public Level As Long            ' depth in the tree, root = 0
Public Expanded As Boolean
Public Children As Collection   ' of clsFENode

Private Sub Class_Initialize()
    Set Children = New Collection
End Sub
