VERSION 5.00
Begin {C62A69F0-16DC-11CE-9E98-00AA00574A4F} frmFormulaExplorer 
   Caption         =   "Explore Formula"
   ClientHeight    =   3036
   ClientLeft      =   108
   ClientTop       =   456
   ClientWidth     =   4584
   OleObjectBlob   =   "frmFormulaExplorer.frx":0000
   StartUpPosition =   2  'CenterScreen
End
Attribute VB_Name = "frmFormulaExplorer"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
'==============================================================================
' frmFormulaExplorer - "Explore Formula" window.
'
' Code-behind for the UserForm "frmFormulaExplorer". All controls are created at
' run time in BuildLayout, so the form has no binary .frx design data.
'
' Layout (pixels * 0.75 = points):
'   resizable (normal caption, not a tool window, so Win+arrow snapping works),
'   white, client 698 x 491 px, padding 7 px; Esc closes (CancelButton).
'   Opens in the top-right quarter of the screen (the Win+Right, Win+Up
'   position).
'   SplitContainer (top 10 px, splitter 10 px, draggable):
'     RichTextBox  - formula, Segoe UI 8, 66 px high or one line per line of
'                    the formula (AdjustPanelHeightForRichText, max 20)
'     MultiColumnTreeView - Component / Value / Range Address at 50 / 24 / 24 %
'                    of its width, bold 8.25 headers, columns can be dragged
'   ClosePanel (bottom, 48 px): 1 px rule, then 27 x 27 px buttons Help,
'     Go to worksheet, Shortcuts (icons Question_A, Focus_A, Shortcut_A) on the
'     left and a 58 x 27 px Cancel button on the right
' VBA has no tree control (MSComctlLib is ActiveX and not available in 64-bit
' Office), so the tree is drawn in a borderless 3-column ListBox inside a
' bordered panel. The tree lines are
' line-drawing characters in Segoe UI, with small triangle
' markers. The triangles come from a fallback font, which sits the text of
' those rows 2-3 px lower than the other columns. That font is not fixed
' width, so the width of each tree character is measured once (lblMeasure) and
' every line is padded with spaces to its position in points.
' Buttons are clsFEButton.
'
' Selecting a node highlights its part of the formula and selects its range in
' the sheet; selecting the root goes back to the explored cell. Keys:
'   Up / Down     move                 Right / Enter  expand, or drill into a reference
'   Left          collapse / parent    Esc            close
'   Shift+H help  Shift+G worksheet    Shift+X        show the shortcut tip
'==============================================================================
Option Explicit

Private WithEvents lstTree As MSForms.ListBox
Attribute lstTree.VB_VarHelpID = -1
Private WithEvents txtFormula As MSForms.TextBox
Attribute txtFormula.VB_VarHelpID = -1
Private WithEvents splFormula As MSForms.Label    ' the SplitContainer splitter
Attribute splFormula.VB_VarHelpID = -1
Private WithEvents splCol1 As MSForms.Label       ' drag handles on the header edges
Attribute splCol1.VB_VarHelpID = -1
Private WithEvents splCol2 As MSForms.Label
Attribute splCol2.VB_VarHelpID = -1
Private WithEvents btnHelp As clsFEButton
Attribute btnHelp.VB_VarHelpID = -1
Private WithEvents btnSheet As clsFEButton
Attribute btnSheet.VB_VarHelpID = -1
Private WithEvents btnKeys As clsFEButton
Attribute btnKeys.VB_VarHelpID = -1
Private WithEvents btnCancel As clsFEButton
Attribute btnCancel.VB_VarHelpID = -1
Private WithEvents btnEsc As MSForms.CommandButton  ' hidden; Cancel = True catches Esc anywhere in the form
Attribute btnEsc.VB_VarHelpID = -1
Private pnlTree As MSForms.Label                  ' border and background of header + list
Private hdrComponent As MSForms.Label
Private hdrValue As MSForms.Label
Private hdrAddress As MSForms.Label
Private lblHdrRule As MSForms.Label
Private lblRule As MSForms.Label
Private lblEscTip As MSForms.Label                ' shortcut tip shown by Shift+X
Private lblMeasure As MSForms.Label              ' hidden; measures text in the list's font

Private mRoot As clsFENode
Private mRows As Collection          ' clsFENode per visible list row
Private mCaps As Collection          ' Component text (tree lines + label) per visible row
' Widths in points of the tree characters in the list font (MeasureTreeGlyphs)
Private mWSpace As Single, mWVert As Single, mWTee As Single, mWCorner As Single
Private mWHoriz As Single, mWOpen As Single, mWClosed As Single, mWMark As Single
Private mIndent As Single            ' points per tree level
Private mRendering As Boolean
Private mLayingOut As Boolean
Private mListGeom(0 To 3) As Single  ' left, top, width, height of the tree list
Private mBoxH As Single              ' formula box height (the splitter distance)
Private mColW(0 To 2) As Single      ' column widths as fractions of the list width
Private mDragFrom As Single
Private mTipsVisible As Boolean
Private mDocked As Boolean           ' placed again once visible (see UserForm_Activate)
Private mTipsDue As Date

' Window layout, in points
Private Const CLIENT_W As Single = 523.5      ' 698 px
Private Const CLIENT_H As Single = 368.25     ' 491 px
Private Const PAD As Single = 5.25            ' form padding 7 px
Private Const TOP_Y As Single = 7.5           ' Panel2 (7 + 3 px)
Private Const SPLIT_H As Single = 7.5         ' SplitterWidth 10 px
Private Const BOX_MIN As Single = 49.5        ' SplitterDistance 66 px
Private Const CLOSE_H As Single = 36          ' ClosePanel 48 px
Private Const RULE_Y As Single = 7.5          ' Label7 below ClosePanel padding 10 px
Private Const BTN_Y As Single = 14.25         ' buttons at 11 + 6 + 2 px
Private Const BTN_SIZE As Single = 20.25      ' 27 px
Private Const CANCEL_W As Single = 43.5       ' 58 px
Private Const BTN_X0 As Single = 1.5          ' button margin 2 px
Private Const BTN_STEP As Single = 23.25      ' buttons 31 px apart
Private Const HDR_H As Single = 16.5
Private Const SCROLL_W As Single = 15
Private Const MIN_COL As Single = 20
Private Const MIN_W As Single = 250
Private Const MIN_H As Single = 200
Private Const FONT_UI As String = "Segoe UI"
Private Const TREE_GAP As Single = 3          ' points between the marker and the label
Private Const CLR_BORDER As Long = &HB3ADAB    ' RGB(171,173,179), Windows control border
Private Const CLR_HDR_RULE As Long = &HF0F0F0  ' SystemColors.Control
Private Const CLR_RULE As Long = &HA0A0A0      ' Fixed3D 1 px label
Private Const CLR_TIP_BACK As Long = &HE1FFFF  ' SystemColors.Info
Private Const CLR_TIP_EDGE As Long = &H767676

'==============================================================================
' Public API
'==============================================================================

Public Sub ExploreCell(ByVal cell As Range)
    Dim lines As Long
    Set mRoot = BuildTree(cell)
    ' AdjustPanelHeightForRichText(20): one font height (13 px) per line of the
    ' formula, at least the designer's 66 px.
    lines = UBound(Split(cell.Cells(1, 1).formula, vbLf)) + 1
    If lines > 20 Then lines = 20
    mBoxH = lines * 9.75 + 0.75
    If mBoxH < BOX_MIN Then mBoxH = BOX_MIN
    Render mRoot
End Sub

' Automation hooks (used by the tests)
Public Sub PressKey(ByVal key As String)
    Select Case UCase$(key)
        Case "D": If lstTree.ListIndex < lstTree.ListCount - 1 Then lstTree.ListIndex = lstTree.ListIndex + 1
        Case "U": If lstTree.ListIndex > 0 Then lstTree.ListIndex = lstTree.ListIndex - 1
        Case "R", "E": RightKey
        Case "L": LeftKey
    End Select
End Sub

Public Function Snapshot() As String
    Dim r As Long, s As String
    s = "FORMULA " & txtFormula.text & vbLf & _
        "HIGHLIGHT " & Mid$(txtFormula.text, txtFormula.SelStart + 1, txtFormula.SelLength) & vbLf & _
        "SELECTED " & lstTree.ListIndex & vbLf & _
        "GEOM list " & lstTree.Left & "," & lstTree.Top & "," & lstTree.Width & "," & lstTree.Height & _
        " form " & Me.InsideWidth & "," & Me.InsideHeight & _
        " box " & txtFormula.Height & vbLf & _
        "POS " & Me.Left & "," & Me.Top & "," & Me.Width & "," & Me.Height & vbLf & _
        "GLYPHS space " & mWSpace & " vert " & mWVert & " tee " & mWTee & " corner " & mWCorner & _
        " horiz " & mWHoriz & " open " & mWOpen & " closed " & mWClosed & vbLf & _
        "COLS " & lstTree.ColumnWidths & vbLf
    For r = 0 To lstTree.ListCount - 1
        s = s & lstTree.List(r, 0) & " | " & lstTree.List(r, 1) & " | " & lstTree.List(r, 2) & vbLf
    Next
    Snapshot = s
End Function

' Called by FE_HideShortcutTips (Application.OnTime) 15 s after the tip appeared.
Public Sub HideShortcutTipsIfDue()
    If mTipsVisible And Now >= mTipsDue - TimeSerial(0, 0, 1) Then SetShortcutTips False
End Sub

'==============================================================================
' Layout
'==============================================================================

Private Sub UserForm_Initialize()
    Set mRows = New Collection
    mColW(0) = 50 / 98: mColW(1) = 24 / 98: mColW(2) = 24 / 98   ' SetColumnWidths 50 / 24 / 24 %
    BuildLayout
    MakeFormResizable Me
    Me.Width = CLIENT_W + (Me.Width - Me.InsideWidth)
    Me.Height = CLIENT_H + (Me.Height - Me.InsideHeight)
    ' Open in the top-right quarter of the screen instead of the centre
    Me.StartUpPosition = 0                       ' Manual: Show keeps the position
    If Not DockFormTopRight(Me) Then Me.StartUpPosition = 2
    LayoutAll
End Sub

Private Sub BuildLayout()
    Dim iconSize As Single

    Me.caption = "Explore Formula"
    Me.BackColor = vbWhite

    Set txtFormula = Me.Controls.Add("Forms.TextBox.1", "txtFormula")
    With txtFormula
        .Multiline = True
        .WordWrap = True
        .ScrollBars = fmScrollBarsVertical
        .Locked = True                    ' ReadOnly, still selectable
        .HideSelection = False            ' keep the highlight while the tree has focus
        .Font.name = FONT_UI
        .Font.size = 8
        .ForeColor = vbBlack
        .SpecialEffect = fmSpecialEffectFlat
        .BorderStyle = fmBorderStyleSingle
        .BorderColor = CLR_BORDER
        .TabStop = False
    End With
    Set splFormula = AddSplitter("splFormula", fmMousePointerSizeNS)

    ' Tree panel: bordered background first, so the header and list sit on top of it
    Set pnlTree = Me.Controls.Add("Forms.Label.1", "pnlTree")
    With pnlTree
        .caption = ""
        .BackColor = vbWhite
        .SpecialEffect = fmSpecialEffectFlat
        .BorderStyle = fmBorderStyleSingle
        .BorderColor = CLR_BORDER
    End With
    Set hdrComponent = AddHeader("hdrComponent", "Component")
    Set hdrValue = AddHeader("hdrValue", "Value")
    Set hdrAddress = AddHeader("hdrAddress", "Range Address")
    Set lblHdrRule = AddRule("lblHdrRule", CLR_HDR_RULE)

    Set lstTree = Me.Controls.Add("Forms.ListBox.1", "lstTree")
    ' Size the list before setting ColumnCount: a runtime-created ListBox keeps
    ' snapping back to the size it had when its columns were set up.
    lstTree.Move PAD, 80, CLIENT_W - 2 * PAD, 200
    With lstTree
        .ColumnCount = 3
        .IntegralHeight = False
        .Font.name = FONT_UI
        .Font.size = 8.25
        .SpecialEffect = fmSpecialEffectFlat
        .BorderStyle = fmBorderStyleNone
    End With

    Set splCol1 = AddSplitter("splCol1", fmMousePointerSizeWE)
    Set splCol2 = AddSplitter("splCol2", fmMousePointerSizeWE)

    Set lblRule = AddRule("lblRule", CLR_RULE)

    ' SetButtonImage draws the icon 8 px inside each edge of the 27 px button,
    ' scaled with the screen DPI with the rest of the layout.
    iconSize = BTN_SIZE - 12 * 96 / ScreenDpi()
    Set btnHelp = AddButton("btnHelp", "", "Shift+H: Watch a video tutorial and access additional explanations.")
    btnHelp.SetIcon Me, FEIcon("Help"), iconSize
    Set btnSheet = AddButton("btnSheet", "", "Shift+G: Focus sheet.")
    btnSheet.SetIcon Me, FEIcon("Sheet"), iconSize
    Set btnKeys = AddButton("btnKeys", "", "Shift+X: Show keyboard shortcuts.")
    btnKeys.SetIcon Me, FEIcon("Shortcuts"), iconSize
    Set btnCancel = AddButton("btnCancel", "Cancel", "Close.")

    ' Esc closes the window whichever control has
    ' the focus. A CommandButton with Cancel = True does that; it sits outside
    ' the visible area.
    Set btnEsc = Me.Controls.Add("Forms.CommandButton.1", "btnEsc")
    With btnEsc
        .Cancel = True
        .TabStop = False
        .TakeFocusOnClick = False
        .Move -200, -200, 10, 10
    End With

    Set lblMeasure = Me.Controls.Add("Forms.Label.1", "lblMeasure")
    With lblMeasure
        .Font.name = lstTree.Font.name
        .Font.size = lstTree.Font.size
        .WordWrap = False
        .AutoSize = True
        .Visible = False
    End With
    MeasureTreeGlyphs

    Set lblEscTip = Me.Controls.Add("Forms.Label.1", "lblEscTip")
    With lblEscTip
        .caption = "ESC"
        .Font.name = FONT_UI
        .Font.size = 9
        .BackColor = CLR_TIP_BACK
        .BorderStyle = fmBorderStyleSingle
        .BorderColor = CLR_TIP_EDGE
        .TextAlign = fmTextAlignCenter
        .WordWrap = False
        .AutoSize = True
        .Visible = False
    End With
End Sub

' Places every control for the current window size.
Private Sub LayoutAll()
    Dim w As Single, h As Single, boxH As Single, maxBox As Single
    Dim t As Single, treeH As Single, Y As Single

    If lstTree Is Nothing Or mLayingOut Then Exit Sub
    mLayingOut = True

    w = Me.InsideWidth - 2 * PAD
    h = Me.InsideHeight
    If w < 100 Then w = 100

    boxH = mBoxH
    maxBox = h - TOP_Y - SPLIT_H - HDR_H - 25 - CLOSE_H - PAD
    If boxH > maxBox Then boxH = maxBox
    If boxH < 15 Then boxH = 15
    txtFormula.Move PAD, TOP_Y, w, boxH
    splFormula.Move PAD, TOP_Y + boxH, w, SPLIT_H

    t = TOP_Y + boxH + SPLIT_H
    treeH = h - PAD - CLOSE_H - t
    If treeH < HDR_H + 25 Then treeH = HDR_H + 25
    pnlTree.Move PAD, t, w, treeH
    lblHdrRule.Move PAD + 1, t + HDR_H, w - 2, 0.75
    mListGeom(0) = PAD + 1: mListGeom(1) = t + HDR_H + 1
    mListGeom(2) = w - 2:   mListGeom(3) = treeH - HDR_H - 2
    ApplyColumns

    Y = t + treeH
    lblRule.Move PAD, Y + RULE_Y, w, 0.75
    btnHelp.Move PAD + BTN_X0, Y + BTN_Y, BTN_SIZE, BTN_SIZE
    btnSheet.Move PAD + BTN_X0 + BTN_STEP, Y + BTN_Y, BTN_SIZE, BTN_SIZE
    btnKeys.Move PAD + BTN_X0 + 2 * BTN_STEP, Y + BTN_Y, BTN_SIZE, BTN_SIZE
    btnCancel.Move PAD + w - BTN_X0 - CANCEL_W, Y + BTN_Y, CANCEL_W, BTN_SIZE
    lblEscTip.Move btnCancel.Left, btnCancel.Top    ' ToolTip.Show(text, cancel_Button, 0, 0)

    mLayingOut = False
End Sub

Private Sub ApplyColumns()
    Dim inner As Single, c0 As Long, c1 As Long, c2 As Long, X As Single, t As Single

    inner = mListGeom(2) - SCROLL_W
    c1 = CLng(inner * mColW(1))
    c2 = CLng(inner * mColW(2))
    c0 = CLng(inner) - c1 - c2

    ' ColumnWidths must come first: assigning it resets the ListBox to its default size
    lstTree.ColumnWidths = c0 & " pt;" & c1 & " pt;" & c2 & " pt"
    SizeList

    X = mListGeom(0)
    t = pnlTree.Top + 1
    PlaceHeader hdrComponent, X + 3, t, c0 - 6
    PlaceHeader hdrValue, X + c0 + 3, t, c1 - 6
    PlaceHeader hdrAddress, X + c0 + c1 + 3, t, c2 - 6
    splCol1.Move X + c0 - 4, t, 8, HDR_H - 1
    splCol2.Move X + c0 + c1 - 4, t, 8, HDR_H - 1
End Sub

Private Sub SizeList()
    lstTree.Move mListGeom(0), mListGeom(1), mListGeom(2), mListGeom(3)
End Sub

Private Function AddHeader(ByVal nm As String, ByVal text As String) As MSForms.Label
    Dim c As MSForms.Label
    Set c = Me.Controls.Add("Forms.Label.1", nm)
    c.caption = text
    c.Font.name = FONT_UI
    c.Font.size = 8.25
    c.Font.Bold = True
    c.ForeColor = vbBlack
    c.BackStyle = fmBackStyleTransparent
    c.WordWrap = False
    Set AddHeader = c
End Function

Private Sub PlaceHeader(ByVal c As MSForms.Label, ByVal L As Single, ByVal t As Single, ByVal w As Single)
    If w < 1 Then w = 1
    c.Move L, t + 2.5, w, HDR_H - 3
End Sub

Private Function AddRule(ByVal nm As String, ByVal color As Long) As MSForms.Label
    Dim c As MSForms.Label
    Set c = Me.Controls.Add("Forms.Label.1", nm)
    c.caption = ""
    c.BackColor = color
    c.BackStyle = fmBackStyleOpaque
    c.BorderStyle = fmBorderStyleNone
    Set AddRule = c
End Function

Private Function AddSplitter(ByVal nm As String, ByVal pointer As Long) As MSForms.Label
    Dim c As MSForms.Label
    Set c = Me.Controls.Add("Forms.Label.1", nm)
    c.caption = ""
    c.BackStyle = fmBackStyleTransparent
    c.BorderStyle = fmBorderStyleNone
    c.MousePointer = pointer
    Set AddSplitter = c
End Function

Private Function AddButton(ByVal nm As String, ByVal caption As String, ByVal tip As String) As clsFEButton
    Dim b As New clsFEButton
    b.Init Me, nm, caption, FONT_UI, 8, tip
    Set AddButton = b
End Function

'==============================================================================
' Tree rendering
'==============================================================================

' Rebuilds the visible rows and selects the given node.
Private Sub Render(ByVal selectNode As clsFENode)
    Dim arr() As Variant, i As Long, node As clsFENode, sel As Long

    Set mRows = New Collection
    Set mCaps = New Collection
    CollectVisible mRoot, "", True
    ReDim arr(0 To mRows.count - 1, 0 To 2)
    sel = 0
    For i = 1 To mRows.count
        Set node = mRows(i)
        arr(i - 1, 0) = mCaps(i)
        arr(i - 1, 1) = node.ValueText
        arr(i - 1, 2) = node.AddressText
        If node Is selectNode Then sel = i - 1
    Next

    mRendering = True                    ' no Click handling while the list is rebuilt
    lstTree.List = arr
    LayoutAll                            ' assigning List resets the list size
    lstTree.ListIndex = sel
    mRendering = False
    OnSelect
End Sub

' Adds the node and its expanded descendants as rows. more holds one flag per
' ancestor below the root ("1" = that ancestor has a sibling below it, so its
' parent's line continues); isLast says whether the node is its parent's last child.
Private Sub CollectVisible(ByVal node As clsFENode, ByVal more As String, ByVal isLast As Boolean)
    Dim c As clsFENode, i As Long, childMore As String

    mRows.Add node
    mCaps.Add TreeCaption(node, more, isLast)
    If node.level > 0 Then childMore = more & IIf(isLast, "0", "1")
    If node.Expanded Then
        For Each c In node.Children
            i = i + 1
            CollectVisible c, childMore, (i = node.Children.count)
        Next
    End If
End Sub

' The Component text of a row. Level k's marker starts at k * mIndent; a
' child's line runs down from the middle of its parent's marker:
'   v Initial selection: I11
'   +--v SUM
'      |--- I10
'      +--- E15
' Each character is placed at its position in points by padding with spaces,
' so the lines stay within half a space of where they belong.
Private Function TreeCaption(ByVal node As clsFENode, ByVal more As String, ByVal isLast As Boolean) As String
    Dim s As String, w As Single, k As Long, L As Long, markX As Single

    L = node.level
    For k = 1 To L - 1
        If Mid$(more, k, 1) = "1" Then
            PadTo s, w, MarkMid(k - 1) - mWVert / 2
            AddText s, w, ChrW$(&H2502), mWVert                           ' vertical line
        End If
    Next
    markX = L * mIndent
    If L > 0 Then
        If isLast Then
            PadTo s, w, MarkMid(L - 1) - mWCorner / 2
            AddText s, w, ChrW$(&H2514), mWCorner                         ' corner
        Else
            PadTo s, w, MarkMid(L - 1) - mWTee / 2
            AddText s, w, ChrW$(&H251C), mWTee                            ' tee
        End If
        ' horizontal line up to the marker, or for a leaf across the marker's
        ' place, stopping short of the label
        If node.Children.count = 0 Then
            Do While w + mWHoriz <= markX + mWMark
                AddText s, w, ChrW$(&H2500), mWHoriz
            Loop
        Else
            Do While w + mWHoriz / 2 < markX
                AddText s, w, ChrW$(&H2500), mWHoriz
            Loop
        End If
    End If
    If node.Children.count > 0 Then
        If node.Expanded Then
            PadTo s, w, markX + (mWMark - mWOpen) / 2
            AddText s, w, ChrW$(&H25BE), mWOpen                           ' small down-pointing triangle
        Else
            PadTo s, w, markX + (mWMark - mWClosed) / 2
            AddText s, w, ChrW$(&H25B8), mWClosed                         ' small right-pointing triangle
        End If
    End If
    PadTo s, w, markX + mWMark + TREE_GAP
    TreeCaption = s & node.Label
End Function

' Middle of the marker of a level-k row, where its children's line runs.
Private Function MarkMid(ByVal k As Long) As Single
    MarkMid = k * mIndent + mWMark / 2
End Function

Private Sub PadTo(ByRef s As String, ByRef w As Single, ByVal X As Single)
    Do While w + mWSpace / 2 < X
        AddText s, w, " ", mWSpace
    Loop
End Sub

Private Sub AddText(ByRef s As String, ByRef w As Single, ByVal t As String, ByVal tw As Single)
    s = s & t
    w = w + tw
End Sub

' Widths of the tree characters in the list's font: a run of 20 minus a single
' one, divided by 19, so the label's own margins cancel out.
Private Sub MeasureTreeGlyphs()
    mWSpace = GlyphWidth(" ")
    mWVert = GlyphWidth(ChrW$(&H2502))
    mWTee = GlyphWidth(ChrW$(&H251C))
    mWCorner = GlyphWidth(ChrW$(&H2514))
    mWHoriz = GlyphWidth(ChrW$(&H2500))
    mWOpen = GlyphWidth(ChrW$(&H25BE))
    mWClosed = GlyphWidth(ChrW$(&H25B8))
    mWMark = mWOpen
    If mWClosed > mWMark Then mWMark = mWClosed
    If mWSpace <= 0 Then mWSpace = 2.5
    If mWHoriz <= 0 Then mWHoriz = 5
    ' One level: from the middle of the parent's marker, the corner and one
    ' horizontal line end exactly at the child's marker (about 19 px in Segoe UI).
    mIndent = mWMark / 2 + mWCorner / 2 + mWHoriz
End Sub

Private Function GlyphWidth(ByVal ch As String) As Single
    Dim one As Single
    lblMeasure.caption = "x" & ch & "x"
    one = lblMeasure.Width
    lblMeasure.caption = "x" & Replace(Space$(20), " ", ch) & "x"
    GlyphWidth = (lblMeasure.Width - one) / 19
End Function

Private Function CurrentNode() As clsFENode
    If lstTree.ListIndex < 0 Or lstTree.ListIndex >= mRows.count Then Exit Function
    Set CurrentNode = mRows(lstTree.ListIndex + 1)
End Function

' Show the node's formula with its part highlighted; select its range in the sheet.
Private Sub OnSelect()
    Dim node As clsFENode
    Set node = CurrentNode()
    If node Is Nothing Then Exit Sub

    If txtFormula.text <> node.formula Then txtFormula.text = node.formula
    txtFormula.SelStart = node.HiStart
    txtFormula.SelLength = node.HiLen

    If Not node.target Is Nothing Then ShowRange node.target
End Sub

'==============================================================================
' Navigation
'==============================================================================

' Right (ProcessCmdKey) and Enter: expand / go to the first child, or on a
' node without children drill into its reference (DrillDown).
Private Sub RightKey()
    Dim node As clsFENode, msg As String
    Set node = CurrentNode()
    If node Is Nothing Then Exit Sub

    If node.Children.count > 0 Then
        If node.Expanded Then
            lstTree.ListIndex = lstTree.ListIndex + 1          ' first child
        Else
            node.Expanded = True
            Render node
        End If
    ElseIf Not node.target Is Nothing Then
        msg = DrillInto(node)
        If Len(msg) > 0 Then
            MsgBox msg, vbExclamation, "Explore Formula"
        Else
            Render node
        End If
    End If
End Sub

Private Sub LeftKey()
    Dim node As clsFENode, i As Long
    Set node = CurrentNode()
    If node Is Nothing Then Exit Sub

    If node.Expanded And node.Children.count > 0 Then
        node.Expanded = False
        Render node
    Else
        For i = lstTree.ListIndex To 1 Step -1                   ' parent = nearest row above, one level up
            If mRows(i).level = node.level - 1 Then
                lstTree.ListIndex = i - 1
                Exit For
            End If
        Next
    End If
End Sub

' ShowShortcutButtonClick: toggles the "ESC" tip on the Cancel button, which
' disappears by itself after 15 s.
Private Sub ToggleShortcutTips()
    SetShortcutTips Not mTipsVisible
End Sub

Private Sub SetShortcutTips(ByVal show As Boolean)
    mTipsVisible = show
    lblEscTip.Visible = show
    If show Then
        lblEscTip.ZOrder fmZOrderFront
        mTipsDue = Now + TimeSerial(0, 0, 15)
        Application.OnTime mTipsDue, "'" & ThisWorkbook.name & "'!FE_HideShortcutTips"
    End If
End Sub

'==============================================================================
' Events
'==============================================================================

' Form2_Load ends with MultiColumnTreeView1.Focus(): the keys go to the tree.
Private Sub UserForm_Activate()
    ' The invisible resize border is only known once the window is on screen,
    ' so dock again to make the visible frame meet the screen edges.
    If Not mDocked Then
        mDocked = True
        If Me.StartUpPosition = 0 Then DockFormTopRight Me
    End If
    lstTree.SetFocus
End Sub

Private Sub btnEsc_Click()
    Unload Me
End Sub

Private Sub UserForm_Resize()
    If mLayingOut Or lstTree Is Nothing Then Exit Sub
    If Me.Width < MIN_W Then Me.Width = MIN_W
    If Me.Height < MIN_H Then Me.Height = MIN_H
    LayoutAll
End Sub

Private Sub lstTree_Click()
    If Not mRendering Then OnSelect
End Sub

' The tree's own double-click: expand / collapse.
Private Sub lstTree_DblClick(ByVal Cancel As MSForms.ReturnBoolean)
    Dim node As clsFENode
    Set node = CurrentNode()
    If node Is Nothing Then Exit Sub
    If node.Children.count > 0 Then
        node.Expanded = Not node.Expanded
        Render node
    End If
End Sub

Private Sub lstTree_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    HandleKey KeyCode, Shift
End Sub

Private Sub txtFormula_KeyDown(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    HandleKey KeyCode, Shift
End Sub

' Keyboard handling for the tree.
Private Sub HandleKey(ByVal KeyCode As MSForms.ReturnInteger, ByVal Shift As Integer)
    Select Case KeyCode
        Case vbKeyRight, vbKeyReturn
            If Shift = 0 Then KeyCode = 0: RightKey
        Case vbKeyLeft
            If Shift = 0 Then KeyCode = 0: LeftKey
        Case vbKeyEscape
            KeyCode = 0
            Unload Me
        Case vbKeyH
            If Shift = 1 Then KeyCode = 0: OpenFormulaHelpPage
        Case vbKeyG
            If Shift = 1 Then KeyCode = 0: FocusWorksheet
        Case vbKeyX
            If Shift = 1 Then KeyCode = 0: ToggleShortcutTips
    End Select
End Sub

' The splitter under the formula box. The handle moves with the mouse, so Y
' stays relative to where the drag started.
Private Sub splFormula_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    mDragFrom = Y
End Sub

Private Sub splFormula_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If Button <> 1 Then Exit Sub
    mBoxH = txtFormula.Height + (Y - mDragFrom)
    LayoutAll
End Sub

Private Sub splCol1_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    mDragFrom = X
End Sub

Private Sub splCol1_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If Button = 1 Then ResizeColumn 0, X - mDragFrom
End Sub

Private Sub splCol2_MouseDown(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    mDragFrom = X
End Sub

Private Sub splCol2_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    If Button = 1 Then ResizeColumn 1, X - mDragFrom
End Sub

' Column i grows by dx; the other columns shrink in proportion
' (Z11_Functions_FrontEnd_Listviews.ResizeTreeViewColumnsProportionally).
Private Sub ResizeColumn(ByVal i As Long, ByVal dx As Single)
    Dim inner As Single, w(0 To 2) As Single, others As Single, k As Long, f As Single
    If dx = 0 Then Exit Sub
    inner = mListGeom(2) - SCROLL_W
    For k = 0 To 2
        w(k) = inner * mColW(k)
        If k <> i Then others = others + w(k)
    Next
    If others - dx <= 0 Then Exit Sub
    f = (others - dx) / others
    w(i) = w(i) + dx
    For k = 0 To 2
        If k <> i Then w(k) = w(k) * f
        If w(k) < MIN_COL Then Exit Sub
    Next
    For k = 0 To 2
        mColW(k) = w(k) / inner
    Next
    ApplyColumns
End Sub

' Labels have no MouseLeave: clear the hover colour when the mouse is elsewhere.
Private Sub ClearHot()
    btnHelp.Hot = False
    btnSheet.Hot = False
    btnKeys.Hot = False
    btnCancel.Hot = False
End Sub

Private Sub UserForm_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    ClearHot
End Sub

Private Sub lstTree_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    ClearHot
End Sub

Private Sub txtFormula_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    ClearHot
End Sub

Private Sub btnHelp_Click()
    OpenFormulaHelpPage
End Sub

Private Sub btnSheet_Click()
    FocusWorksheet
End Sub

Private Sub btnKeys_Click()
    ToggleShortcutTips
End Sub

Private Sub btnCancel_Click()
    Unload Me
End Sub


