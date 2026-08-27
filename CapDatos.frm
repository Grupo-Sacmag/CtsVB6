VERSION 5.00
Begin VB.Form CapDatos 
   Caption         =   "Contabilidad General-Datos de la Empresa"
   ClientHeight    =   2505
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   7740
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2505
   ScaleWidth      =   7740
   StartUpPosition =   3  'Windows Default
   Begin VB.TextBox Text4 
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   3840
      MaxLength       =   6
      TabIndex        =   7
      Top             =   1800
      Width           =   1695
   End
   Begin VB.TextBox Text3 
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   5640
      MaxLength       =   4
      TabIndex        =   5
      Top             =   1080
      Width           =   1815
   End
   Begin VB.TextBox Text2 
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   1680
      MaxLength       =   13
      TabIndex        =   3
      Top             =   1005
      Width           =   1935
   End
   Begin VB.TextBox Text1 
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   1680
      MaxLength       =   64
      TabIndex        =   1
      Top             =   240
      Width           =   5775
   End
   Begin VB.Label Label4 
      Alignment       =   1  'Right Justify
      Caption         =   "Nombre del archivo : "
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   120
      TabIndex        =   6
      Top             =   1800
      Width           =   3495
   End
   Begin VB.Label Label3 
      Alignment       =   1  'Right Justify
      Caption         =   "AÑO"
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   3840
      TabIndex        =   4
      Top             =   1080
      Width           =   1575
   End
   Begin VB.Label Label2 
      Alignment       =   1  'Right Justify
      Caption         =   "R.F.C.  "
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   120
      TabIndex        =   2
      Top             =   1020
      Width           =   1455
   End
   Begin VB.Label Label1 
      Alignment       =   1  'Right Justify
      Caption         =   "Nombre: "
      BeginProperty Font 
         Name            =   "Arial"
         Size            =   12
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   120
      TabIndex        =   0
      Top             =   240
      Width           =   1455
   End
End
Attribute VB_Name = "CapDatos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Modif_General As Integer
Private Sub Form_Activate()
   Dim Aceptacion As Integer
   If Text1.Text <> "" Then
       Aceptacion = MsgBox("Esta a punto de modificar los datos de la empresa " & Chr(13) & _
                 " ¿ Desea continuar ? ", vbOKCancel)
       If Aceptacion = vbCancel Then Unload CapDatos: Exit Sub
   End If
     Text1_GotFocus
End Sub

Private Sub Form_Load()

   'If LOF(1) > 1 Then
     Get 1, 1, Datos
     Text1.Text = Trim(Datos.D1)
     Text2.Text = Trim(Datos.D2)
     Text3.Text = Trim(Datos.a_o)
     Text4.Text = Trim(Datos.No_arch)
     
   'End If
End Sub

Private Sub Form_Unload(Cancel As Integer)
  Dim Grb As Integer
   If Modif_General = 1 Then
     Grb = MsgBox("¿Los datos de la empresa fueron modificados" & Chr(13) & _
            "desea guardar los cambios ?", vbYesNo)
     If Grb = vbYes Then
          Get 1, 1, Datos
          Datos.D1 = Text1.Text: Datos.D2 = Text2.Text: Datos.a_o = Text3.Text
          Datos.No_arch = Text4.Text
          Put 1, 1, Datos
          Modif_General = 0
     End If
   End If
End Sub

Private Sub Text1_GotFocus()
      SendKeys "{end}"
      Modif_General = 1
End Sub

Private Sub Text1_LostFocus()
  If Text1.Text <> "" Then
      Text1.Text = UCase(Text1.Text)
  End If
End Sub

Private Sub Text2_LostFocus()
   If Text2.Text <> "" Then
      Text2.Text = UCase(Text2.Text)
  End If
End Sub
