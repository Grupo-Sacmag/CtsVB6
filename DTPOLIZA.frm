VERSION 5.00
Begin VB.Form DTPOLIZA 
   Caption         =   "DATOS POLIZA"
   ClientHeight    =   1515
   ClientLeft      =   60
   ClientTop       =   450
   ClientWidth     =   4680
   Icon            =   "DTPOLIZA.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   1515
   ScaleWidth      =   4680
   StartUpPosition =   3  'Windows Default
   Begin VB.CommandButton Command1 
      Caption         =   "ACEPTAR"
      Height          =   375
      Left            =   120
      TabIndex        =   6
      Top             =   240
      Width           =   1095
   End
   Begin VB.TextBox Text3 
      Height          =   285
      Left            =   1320
      TabIndex        =   5
      Top             =   960
      Width           =   3255
   End
   Begin VB.TextBox Text2 
      Height          =   375
      Left            =   3600
      TabIndex        =   3
      Top             =   240
      Width           =   615
   End
   Begin VB.TextBox Text1 
      Height          =   375
      Left            =   1920
      TabIndex        =   1
      Top             =   240
      Width           =   615
   End
   Begin VB.Label Label3 
      Alignment       =   1  'Right Justify
      Caption         =   "Redacción"
      Height          =   285
      Left            =   240
      TabIndex        =   4
      Top             =   960
      Width           =   855
   End
   Begin VB.Label Label2 
      Alignment       =   1  'Right Justify
      Caption         =   "Día"
      Height          =   375
      Left            =   2760
      TabIndex        =   2
      Top             =   240
      Width           =   615
   End
   Begin VB.Label Label1 
      Alignment       =   1  'Right Justify
      Caption         =   "Mes"
      Height          =   375
      Left            =   1320
      TabIndex        =   0
      Top             =   240
      Width           =   495
   End
End
Attribute VB_Name = "DTPOLIZA"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Sub Command1_Click()
     If IsNumeric(Text1.Text) Then
        Select Case (Text1.Text)
          Case 1 To 13
            respuesta = MsgBox("Es una poliza del mes de " & Chr(13) & _
                    Mm(Text1.Text), vbYesNo)
            If respuesta = 7 Then Exit Sub
          Case Else
        MsgBox "El Mes No Puede Ser Mayor de 13(Incorporación)", vbCritical
        Exit Sub
        End Select
     End If
     If IsNumeric(Text2.Text) Then
        If Text2.Text < 1 Or Text2.Text > dd(Text1.Text) Then
             MsgBox "El dia No Puede Ser Mayor de" & Chr(13) _
                 & dd(Text1.Text), vbCritical
            Exit Sub
        End If
     End If
     Text3.Text = UCase(LTrim(Text3.Text))
     If Text3.Text = "" Then
        MsgBox "La Poliza no se puede archivar sin redacción", vbCritical
     Exit Sub
     End If
End Sub
