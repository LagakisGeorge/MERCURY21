VERSION 5.00
Begin VB.Form par1da 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Dialog Caption"
   ClientHeight    =   3195
   ClientLeft      =   2760
   ClientTop       =   3750
   ClientWidth     =   6030
   ControlBox      =   0   'False
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3195
   ScaleWidth      =   6030
   ShowInTaskbar   =   0   'False
   Begin VB.TextBox NUMBER 
      Height          =   405
      Left            =   5160
      TabIndex        =   8
      Text            =   "1"
      Top             =   2280
      Width           =   495
   End
   Begin VB.ComboBox SYSK 
      Height          =   315
      ItemData        =   "par1da.frx":0000
      Left            =   1680
      List            =   "par1da.frx":0016
      Style           =   2  'Dropdown List
      TabIndex        =   7
      Top             =   2280
      Width           =   3255
   End
   Begin VB.ComboBox EIDMETAF 
      Height          =   315
      ItemData        =   "par1da.frx":0054
      Left            =   1680
      List            =   "par1da.frx":006D
      Style           =   2  'Dropdown List
      TabIndex        =   6
      Top             =   1560
      Width           =   3135
   End
   Begin VB.TextBox ARKYKL 
      Height          =   405
      Left            =   1680
      TabIndex        =   4
      Top             =   960
      Width           =   2055
   End
   Begin VB.TextBox CARRIERAFM 
      Height          =   405
      Left            =   1680
      TabIndex        =   2
      Top             =   240
      Width           =   2055
   End
   Begin VB.CommandButton CancelButton 
      Caption         =   "Áêõñï"
      Height          =   375
      Left            =   4680
      TabIndex        =   1
      Top             =   600
      Width           =   1215
   End
   Begin VB.CommandButton OKButton 
      Caption         =   "OK"
      Height          =   375
      Left            =   4680
      TabIndex        =   0
      Top             =   120
      Width           =   1215
   End
   Begin VB.Label Label3 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "Áñéèìüò"
      Height          =   195
      Left            =   5160
      TabIndex        =   9
      Top             =   1920
      Width           =   600
   End
   Begin VB.Label Label2 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "ÁÑ.ÊÕÊË.ÌÅÔÁÖ.ÌÅÓÏÕ"
      Height          =   195
      Left            =   120
      TabIndex        =   5
      Top             =   1080
      Width           =   1380
   End
   Begin VB.Label Label1 
      AutoSize        =   -1  'True
      BackStyle       =   0  'Transparent
      Caption         =   "ÁÖÌ ÌÅÔÁÖÏÑÅÁ"
      Height          =   195
      Left            =   120
      TabIndex        =   3
      Top             =   360
      Width           =   1380
   End
End
Attribute VB_Name = "par1da"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Option Explicit
Dim F_FORT As Integer

Private Sub CancelButton_Click()
   par1.par11Value.Caption = "cancel"
   Unload Me
End Sub

Private Sub Form_DblClick()

120     PARAMETROI.PARAM.Caption = "PAR1DA"
122     PARAMETROI.SHOW 1


End Sub

Private Sub Form_Load()

 'ARKYKL.Text = GGET_CVALUE("select AYTOK FROM TIM WHERE ID_NUM=" + Me.Caption) 'str(M_ID)
 
  CARRIERAFM.Text = GGET_CVALUE("SELECT TOP 1 AFMPEL FROM MEM ORDER BY ID")

  F_FORT = Val(FINDPARAMETROI(-1, "PAR1DA", "F_FORT", "2", "1 ÖÄ× 2 ÖÉ× 3 Ðëïßï 4 ÔñÝíï 5 ÁåñïðëÜíï 6 ËïéðÜ  7 ¢íåõ")) '
If F_FORT = 0 Or F_FORT > 7 Then
   F_FORT = 2
Else
   
EIDMETAF.Text = EIDMETAF.List(F_FORT - 1)

End If
sysk.Text = sysk.List(2)


End Sub

Private Sub OKButton_Click()
par1.par11Value.Caption = CARRIERAFM.Text + ";" + ARKYKL.Text + ";" + EIDMETAF.Text + ";" + sysk.Text + ";" + Number.Text
Unload Me
End Sub

'1. Add a new Form named frmMsgBox with BorderStyle = 3 - Fixed Dialog.
'2. Add a Label (lblPrompt) and CommandButton (cmdOK).
'3. Position it relative to the calling form before showing it modally:
'VB
'' Inside your main form:
'Private Sub Command1_Click()
'    With frmMsgBox
'        .Caption = "Notice"
'        .lblPrompt.Caption = "Operation completed successfully."
'        ' Calculate center relative to Me
'        .Left = Me.Left + (Me.Width - .Width) \ 2
'        .Top = Me.Top + (Me.Height - .Height) \ 2
'        .SHOW vbModal, Me
'    End With
'end sub
