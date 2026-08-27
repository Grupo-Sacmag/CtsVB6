VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form CatalCta 
   BackColor       =   &H80000004&
   Caption         =   "Catalogo de cuentas de mayor."
   ClientHeight    =   3195
   ClientLeft      =   60
   ClientTop       =   630
   ClientWidth     =   5340
   Icon            =   "CatalCta.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3195
   ScaleWidth      =   5340
   StartUpPosition =   1  'CenterOwner
   Begin MSFlexGridLib.MSFlexGrid CatCta 
      Height          =   2655
      Left            =   240
      TabIndex        =   0
      Top             =   120
      Width           =   4935
      _ExtentX        =   8705
      _ExtentY        =   4683
      _Version        =   393216
      Rows            =   1
      Cols            =   6
      FixedCols       =   0
      BackColorFixed  =   65535
      BackColorBkg    =   -2147483643
      Appearance      =   0
   End
   Begin VB.Menu Ver 
      Caption         =   "&Ver"
      Index           =   0
      Begin VB.Menu VerAlf 
         Caption         =   "&Alfabetico"
         Index           =   1
      End
      Begin VB.Menu VerNum 
         Caption         =   "&Númerico"
         Index           =   2
      End
      Begin VB.Menu SEP1 
         Caption         =   "-"
      End
      Begin VB.Menu VerSal 
         Caption         =   "&Salida"
         Index           =   3
      End
   End
   Begin VB.Menu CtaEd 
      Caption         =   "&Edición"
      Begin VB.Menu EdCtCopiar 
         Caption         =   "&Copiar"
      End
   End
End
Attribute VB_Name = "CatalCta"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub CatCta_DblClick()
    CatCta_KeyPress 13
End Sub

Private Sub catcta_EnterCell()
   If CatCta.Col > 0 And CatCta.Row > 0 Then
       CatCta.CellBackColor = vbCyan
   End If
End Sub
Private Sub CatCta_LeaveCell()
    If CatCta.Col > 0 And CatCta.Row > 0 Then
        CatCta.CellBackColor = vbWhite
    End If

  End Sub

Private Sub CatCta_RowColChange()
     
     If CatCta.Text <> "" Then valcelant = CatCta.Text
     
End Sub

Private Sub CatCta_KeyPress(KeyAscii As Integer)
         
         If CatCta.Text <> "" Then valcelant = CatCta.Text
         Select Case (KeyAscii)
            Case 13
                trcta.num = (CatCta.TextMatrix(CatCta.Row, 0))
                trcta.nombre = CatCta.TextMatrix(CatCta.Row, 1)
                trcta.donde = CatCta.TextMatrix(CatCta.Row, 2)
                If IsNumeric(CatCta.TextMatrix(CatCta.Row, 3)) Then
                          trcta.inicia = CatCta.TextMatrix(CatCta.Row, 3)
                          Else
                          trcta.inicia = 0
                End If
                If IsNumeric(CatCta.TextMatrix(CatCta.Row, 4)) Then
                        trcta.termina = CatCta.TextMatrix(CatCta.Row, 4)
                        Else
                        trcta.termina = 0
                End If
                ultimo.renglon = ultimo.renglon + 1
                ultimo.ubi = 1
            VerSal_Click 3
         End Select
End Sub


Private Sub EdCtCopiar_Click()
    Dim Temporal1
    Clipboard.Clear
   
   CatCta.Row = 0: CatCta.Col = 0
   CatCta.RowSel = CatCta.Rows - 1
   CatCta.ColSel = CatCta.Cols - 5
 
 difer = CatCta.RowSel - CatCta.Row
   
   For i = CatCta.Row To CatCta.RowSel
      For F = CatCta.Col To CatCta.ColSel
            Temporal1 = Temporal1 + CatCta.TextMatrix(i, F)
            If F < CatCta.ColSel Then
                Temporal1 = Temporal1 & Chr(9)
            End If
      Next F
      Temporal1 = Temporal1 & Chr(13) & Chr(10)
      
   Next i
   Clipboard.SetText Temporal1
End Sub

Private Sub Form_Load()
    CatCta.Row = 0
    CatCta.Col = 0: CatCta.ColWidth(0) = 600: CatCta.CellAlignment = 4: CatCta.Text = "Cuenta"
    CatCta.Col = 1: CatCta.ColWidth(1) = 3680:  CatCta.CellAlignment = 4: CatCta.Text = "Nombre"
    CatCta.Col = 2: CatCta.ColWidth(2) = 80
    CatCta.Col = 3: CatCta.ColWidth(3) = 80
    CatCta.Col = 4: CatCta.ColWidth(4) = 80
    CatCta.Col = 5: CatCta.ColWidth(5) = 80
    Close 2: Open "CATMAY" For Random As #2 Len = Len(CATMAY)
    cm = LOF(2) / Len(CATMAY)
    For r = 1 To cm: Get 2, r, CATMAY
      If Val(CATMAY.B1) > 0 Then
      
        CatCta.AddItem Trim(CATMAY.B1) & Chr(9) & Trim(CATMAY.B2) & Chr(9) & r & Chr(9) & Trim(CATMAY.B4) & Chr(9) & Trim(CATMAY.B5)
      End If
    Next r
    Close 2
    CatCta.Row = 1
    CatCta.Col = 1
    'SendKeys "{end}", 1
End Sub

Private Sub VerAlf_Click(Index As Integer)
    CatCta_LeaveCell
    CatCta.Col = 1
    CatCta.Row = 1
    CatCta_LeaveCell
    CatCta.Sort = 1
End Sub

Private Sub VerNum_Click(Index As Integer)
    CatCta.Col = 0
    CatCta.Row = 1
    CatCta.Sort = 3
End Sub

Private Sub VerSal_Click(Index As Integer)
    Unload CatalCta
End Sub
