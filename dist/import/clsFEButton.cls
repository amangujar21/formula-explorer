VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "clsFEButton"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
'==============================================================================
' clsFEButton - a standard Windows button for the Explore Formula window.
'
' Standard Windows buttons have a grey face,
' thin border, light blue face and blue border under the mouse. MSForms
' CommandButtons draw an old 3-D bevel and top-align nothing useful, so a
' button is built from a background Label (face + border), a transparent
' caption Label centred on it, and optionally an Image with the icon, zoomed
' and centred. Labels and Images never take the focus, so the keyboard stays
' in the tree (TabStop = False).
'==============================================================================
Option Explicit

Public Event Click()

Private WithEvents mBack As MSForms.Label
Attribute mBack.VB_VarHelpID = -1
Private WithEvents mText As MSForms.Label
Attribute mText.VB_VarHelpID = -1
Private WithEvents mIcon As MSForms.Image
Attribute mIcon.VB_VarHelpID = -1
Private mIconSize As Single
Private mHot As Boolean

Private Const CLR_FACE As Long = &HE1E1E1          ' RGB(225,225,225)
Private Const CLR_EDGE As Long = &HADADAD          ' RGB(173,173,173)
Private Const CLR_HOT_FACE As Long = &HFBF1E5      ' RGB(229,241,251)
Private Const CLR_HOT_EDGE As Long = &HD77800      ' RGB(0,120,215)

Public Sub Init(ByVal host As Object, ByVal nm As String, ByVal caption As String, _
                ByVal fontName As String, ByVal fontSize As Single, ByVal tip As String)
    Set mBack = host.Controls.Add("Forms.Label.1", nm & "Back")
    mBack.caption = ""
    mBack.BorderStyle = fmBorderStyleSingle
    mBack.SpecialEffect = fmSpecialEffectFlat
    mBack.ControlTipText = tip

    Set mText = host.Controls.Add("Forms.Label.1", nm)
    With mText
        .caption = caption
        .Font.name = fontName
        .Font.size = fontSize
        .ForeColor = vbBlack
        .BackStyle = fmBackStyleTransparent
        .TextAlign = fmTextAlignCenter
        .WordWrap = False
        .ControlTipText = tip
    End With
    Paint
End Sub

' Adds an icon, drawn size x size points in the middle of the button.
Public Sub SetIcon(ByVal host As Object, ByVal pic As Object, ByVal size As Single)
    Set mIcon = host.Controls.Add("Forms.Image.1", mText.name & "Icon")
    With mIcon
        .BorderStyle = fmBorderStyleNone
        .BackStyle = fmBackStyleTransparent
        .PictureSizeMode = fmPictureSizeModeZoom
        .PictureAlignment = fmPictureAlignmentCenter
        Set .Picture = pic
        .ControlTipText = mText.ControlTipText
    End With
    mIconSize = size
End Sub

Public Sub Move(ByVal L As Single, ByVal t As Single, ByVal w As Single, ByVal h As Single)
    Dim th As Single
    mBack.Move L, t, w, h
    mText.AutoSize = True
    th = mText.Height
    mText.AutoSize = False
    If th > h Then th = h
    mText.Move L, t + (h - th) / 2, w, th
    If Not mIcon Is Nothing Then
        mIcon.Move L + (w - mIconSize) / 2, t + (h - mIconSize) / 2, mIconSize, mIconSize
    End If
End Sub

Public Property Get Left() As Single
    Left = mBack.Left
End Property

Public Property Get Top() As Single
    Top = mBack.Top
End Property

Public Property Get Hot() As Boolean
    Hot = mHot
End Property

Public Property Let Hot(ByVal value As Boolean)
    If value = mHot Then Exit Property
    mHot = value
    Paint
End Property

Private Sub Paint()
    mBack.BackStyle = fmBackStyleOpaque
    If mHot Then
        mBack.BackColor = CLR_HOT_FACE
        mBack.BorderColor = CLR_HOT_EDGE
    Else
        mBack.BackColor = CLR_FACE
        mBack.BorderColor = CLR_EDGE
    End If
End Sub

Private Sub mBack_Click()
    RaiseEvent Click
End Sub

Private Sub mText_Click()
    RaiseEvent Click
End Sub

Private Sub mIcon_Click()
    RaiseEvent Click
End Sub

Private Sub mBack_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    Hot = True
End Sub

Private Sub mText_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    Hot = True
End Sub

Private Sub mIcon_MouseMove(ByVal Button As Integer, ByVal Shift As Integer, ByVal X As Single, ByVal Y As Single)
    Hot = True
End Sub
