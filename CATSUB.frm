VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form CATSUB 
   BackColor       =   &H8000000B&
   Caption         =   "SUBCUENTAS"
   ClientHeight    =   3810
   ClientLeft      =   225
   ClientTop       =   870
   ClientWidth     =   5505
   Icon            =   "CATSUB.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   3810
   ScaleWidth      =   5505
   StartUpPosition =   3  'Windows Default
   Begin MSFlexGridLib.MSFlexGrid CatScta 
      Height          =   2895
      Left            =   240
      TabIndex        =   0
      Top             =   360
      Width           =   4935
      _ExtentX        =   8705
      _ExtentY        =   5106
      _Version        =   393216
      Rows            =   1
      Cols            =   4
      FixedCols       =   0
      BackColorFixed  =   12648384
   End
   Begin VB.Menu VerSb 
      Caption         =   "&Ver"
      Index           =   0
      Begin VB.Menu VerAlf 
         Caption         =   "&Alfabetico"
         Index           =   1
      End
      Begin VB.Menu SEP1 
         Caption         =   "-"
         Index           =   4
      End
      Begin VB.Menu VerNum 
         Caption         =   "&Numerico"
         Index           =   2
      End
      Begin VB.Menu SEP2 
         Caption         =   "-"
         Index           =   5
      End
      Begin VB.Menu VerSal 
         Caption         =   "&Salida"
         Index           =   3
      End
   End
   Begin VB.Menu CatSubEd 
      Caption         =   "&Edición"
      Begin VB.Menu CatSubEdCop 
         Caption         =   "&Copiar"
      End
   End
End
Attribute VB_Name = "CATSUB"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub CatScta_DblClick()
   CatScta_KeyPress 13
End Sub

Private Sub CatScta_EnterCell()
   If CatScta.Col > 0 And CatScta.Row > 0 Then
       CatScta.CellBackColor = vbCyan
   End If
End Sub
Private Sub CatScta_LeaveCell()
    If CatScta.Col > 0 And CatScta.Row > 0 Then
        CatScta.CellBackColor = vbWhite
    End If

  End Sub

Private Sub CatScta_RowColChange()
     
     If CatScta.Text <> "" Then valcelant = CatScta.Text
     
End Sub
Private Sub CatScta_KeyDown(KeyCode As Integer, Shift As Integer)
      Select Case KeyCode
            Case vbKeyDelete
                CatScta.Text = ""
                Text1.Text = CatScta.Text
            Case vbKeyF2
                If CatScta.Text <> "" Then valcelant = CatScta.Text
                Text1.Text = CatScta.Text
                Text1.SetFocus
               
       End Select
End Sub

Private Sub CatScta_KeyPress(KeyAscii As Integer)
         Select Case (KeyAscii)
            Case 13
                trscta.num = CatScta.TextMatrix(CatScta.Row, 0)
                trscta.nombre = CatScta.TextMatrix(CatScta.Row, 1)
                trscta.donde = CatScta.TextMatrix(CatScta.Row, 2)
                ultimo.ubi = 1
                VerSal_Click 3
         End Select
End Sub


Private Sub CatSubEdCop_Click()
       Dim Temporal1
    Clipboard.Clear
  
   CatScta.Row = 0: CatScta.Col = 0
   CatScta.RowSel = CatScta.Rows - 1
   CatScta.ColSel = CatScta.Cols - 3
 
 difer = CatScta.RowSel - CatScta.Row
  
   For i = CatScta.Row To CatScta.RowSel
      For F = CatScta.Col To CatScta.ColSel
            Temporal1 = Temporal1 + CatScta.TextMatrix(i, F)
            If F < CatScta.ColSel Then
                Temporal1 = Temporal1 & Chr(9)
            End If
      Next F
      Temporal1 = Temporal1 & Chr(13) & Chr(10)
      
   Next i
   Clipboard.SetText Temporal1
    
End Sub

Private Sub Form_Load()
On Error GoTo ManipulaSub
    CatScta.Row = 0
    CatScta.Col = 0: CatScta.ColWidth(0) = 600: CatScta.CellAlignment = 4: CatScta.Text = "SubCta"
    CatScta.Col = 1: CatScta.ColWidth(1) = 3680:  CatScta.CellAlignment = 4: CatScta.Text = "Nombre"
    CatScta.Col = 2: CatScta.ColWidth(2) = 80
    CatScta.Col = 3: CatScta.ColWidth(3) = 80
    Rem Close 3: Open "CATAUX" For Random As 3 Len = Len(CATAUX)
    Rem Dm = LOF(3) / Len(CATAUX)
    For r = trcta.inicia To trcta.termina: Get 3, r, CATAUX
      If Val(CATAUX.C1) > 0 Then
       yavas = " " + CATAUX.C2
       
       CatScta.AddItem LTrim(RTrim(CATAUX.C1)) & Chr(9) & yavas & Chr(9) & r
      End If
    Next r
      If CatScta.Rows > 1 Then
        CatScta_LeaveCell
        CatScta.Col = 1
        CatScta.Row = 1
        CatScta_LeaveCell
        CatScta.Sort = 1
        CatScta.Col = 1
        CatScta.Row = 1
 
        CatScta_LeaveCell
        CatScta_EnterCell
        Else
        MsgBox "La cuenta solicitada no tiene auxiliares registrados"
     End If
ManipulaSub:
End Sub

Private Sub VerAlf_Click(Index As Integer)
    CatScta_LeaveCell
    CatScta.Col = 1
    CatScta.Row = 1
    CatScta_EnterCell
    CatScta.Sort = 1
    CatScta_LeaveCell
    CatScta.Col = 1
    CatScta.Row = 1
    CatScta_EnterCell
End Sub


Private Sub VerNum_Click(Index As Integer)
    CatScta.Col = 0
    CatScta.Row = 1
    CatScta.Sort = 3
End Sub

Private Sub VerSal_Click(Index As Integer)
   Unload CATSUB
   
End Sub

