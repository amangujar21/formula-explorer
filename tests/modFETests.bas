Attribute VB_Name = "modFETests"
' Test-only helpers. test.ps1 injects this module into a throwaway copy of the
' add-in; it is never part of the shipped .xlam.
Option Explicit

' Opens the explorer on a cell, presses keys (D/U/R/L, comma separated) and
' returns the window contents plus the address selected in the sheet.
Public Function FE_FormSnapshot(ByVal cell As Range, ByVal keys As String) As String
    Dim k As Variant
    frmFormulaExplorer.ExploreCell cell
    If Len(keys) > 0 Then
        For Each k In Split(keys, ",")
            frmFormulaExplorer.PressKey CStr(k)
        Next
    End If
    FE_FormSnapshot = frmFormulaExplorer.Snapshot & "SHEETSEL " & _
                      ActiveSheet.Name & "!" & Selection.Address(False, False)
    Unload frmFormulaExplorer
End Function

Public Function FE_Tree(ByVal cell As Range) As String
    FE_Tree = TreeToText(BuildTree(cell))
End Function

Public Function FE_Precedents(ByVal cell As Range) As String
    FE_Precedents = PrecedentsToText(cell)
End Function

Public Function FE_Dependents(ByVal cell As Range) As String
    FE_Dependents = DependentsToText(cell)
End Function

' Opens the explorer, sets its outer size in points and returns the snapshot.
Public Function FE_FormResized(ByVal cell As Range, ByVal w As Single, ByVal h As Single) As String
    frmFormulaExplorer.ExploreCell cell
    frmFormulaExplorer.Width = w
    frmFormulaExplorer.Height = h
    FE_FormResized = frmFormulaExplorer.Snapshot
    Unload frmFormulaExplorer
End Function

' Shows the explorer and leaves it open (for screenshots); FE_FormClose closes it.
Public Sub FE_FormShow(ByVal cell As Range, ByVal keys As String, ByVal w As Single, ByVal h As Single)
    Dim k As Variant
    frmFormulaExplorer.ExploreCell cell
    If w > 0 Then frmFormulaExplorer.Width = w
    If h > 0 Then frmFormulaExplorer.Height = h
    If Len(keys) > 0 Then
        For Each k In Split(keys, ",")
            frmFormulaExplorer.PressKey CStr(k)
        Next
    End If
    frmFormulaExplorer.Show vbModeless
End Sub

Public Sub FE_FormClose()
    Unload frmFormulaExplorer
End Sub
