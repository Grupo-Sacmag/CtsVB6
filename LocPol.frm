VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form LocPol 
   Caption         =   "Localizar póliza"
   ClientHeight    =   4875
   ClientLeft      =   60
   ClientTop       =   750
   ClientWidth     =   5055
   Icon            =   "LocPol.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4875
   ScaleWidth      =   5055
   StartUpPosition =   2  'CenterScreen
   Begin MSFlexGridLib.MSFlexGrid LPol1 
      Height          =   4335
      Left            =   120
      TabIndex        =   0
      Top             =   240
      Width           =   4815
      _ExtentX        =   8493
      _ExtentY        =   7646
      _Version        =   393216
      Cols            =   3
      FixedCols       =   0
      BackColor       =   16777215
      BackColorBkg    =   14737632
      Appearance      =   0
   End
   Begin VB.Menu EdPol 
      Caption         =   "&Edicion"
      Begin VB.Menu EdPolCp 
         Caption         =   "&Copiar"
      End
   End
End
Attribute VB_Name = "LocPol"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False

Private Sub EdPolCp_Click()
    Clipboard.Clear
   For i = 1 To LPol1.Rows - 1
      For F = 0 To LPol1.Cols - 1
            Clipboard.SetText Clipboard.GetText + LPol1.TextMatrix(i, F) & Chr(9)
      Next F
      Clipboard.SetText Clipboard.GetText + Chr(13)
   Next i
End Sub

Private Sub Form_Load()
    LPol1.Clear
    LPol1.Row = 0
    LPol1.Col = 0: LPol1.ColWidth(0) = 500:  LPol1.CellAlignment = 4: LPol1.Text = "Poliza"
    LPol1.Col = 1: LPol1.ColWidth(1) = 3350:  LPol1.CellAlignment = 4: LPol1.Text = "Concepto"
    LPol1.Col = 2: LPol1.ColWidth(2) = 500: LPol1.CellFontBold = True: LPol1.CellAlignment = 4: LPol1.Text = "Ref."
    LPol1.Rows = 1
    LocPol.Caption = "Polizas  " + RTrim(Mm(Mes_Act)) + " de " + Datos.a_o
   Close 3
   Open Arch_act For Random As 3 Len = Len(oper)
   cm = LOF(3) / Len(oper)
If cm > 1 Then
   For r = 1 To cm: Get 3, r, oper
        If oper.identi = "A" Then
             numero = Val(oper.CTA)
             num1 = Format(numero, "#####0")
             
             Rem num1 = String(6 - Len(num1), " ") + num1
             
             muestra = num1 & Chr(9) & " " + oper.descr & Chr(9) & Str(r)
            LPol1.AddItem muestra
            
        End If
        
   Next r
   Close 3
   LPol1.Col = 1: LPol1.Row = 1
   Rem Debug.Print ultimo.Impresion; ultimo.num; ultimo.poliza; ultimo.redaccion; ultimo.renglon; ultimo.texto; ultimo.TipoCap; ultimo.ubi
   
   Else
    MsgBox "NO EXISTEN REGITROS EN EL ARCHIVO DE OPERACIONES"
 End If
End Sub

Private Sub LPol1_DblClick()
     LPol1_KeyPress 13
End Sub

Private Sub LPol1_KeyPress(KeyAscii As Integer)
    Select Case KeyAscii
     Case 13
        Hide
        ultimo.num = LPol1.TextMatrix(LPol1.Row, 2)
        Rango_Inic = LPol1.Row: Rango_Final = LPol1.RowSel
        Poliza1.verpoliza
        Hide
        Rem Unload Me
        LPol1.SelectionMode = flexSelectionByRow
     End Select
End Sub
