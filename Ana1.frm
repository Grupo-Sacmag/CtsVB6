VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "MSFLXGRD.OCX"
Begin VB.Form Ana2 
   Appearance      =   0  'Flat
   BackColor       =   &H80000005&
   BorderStyle     =   4  'Fixed ToolWindow
   Caption         =   "Archivos Actualizados :"
   ClientHeight    =   4530
   ClientLeft      =   150
   ClientTop       =   720
   ClientWidth     =   5340
   Icon            =   "Ana1.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   4530
   ScaleWidth      =   5340
   ShowInTaskbar   =   0   'False
   StartUpPosition =   3  'Windows Default
   Begin MSFlexGridLib.MSFlexGrid Verifica1 
      Height          =   3495
      Left            =   120
      TabIndex        =   0
      Top             =   240
      Width           =   5055
      _ExtentX        =   8916
      _ExtentY        =   6165
      _Version        =   393216
      FixedCols       =   0
      BackColorBkg    =   16777215
      BorderStyle     =   0
   End
   Begin VB.Menu AnaCopiar 
      Caption         =   "&Editar"
      Begin VB.Menu EdCop 
         Caption         =   "&Copiar"
         Shortcut        =   ^C
      End
   End
End
Attribute VB_Name = "Ana2"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim PolArchivo As Long, RegArchivo As Long
Sub AnaInicio()
    Verifica1.Cols = 4: Verifica1.Rows = 1
    Verifica1.Row = 0: Verifica1.Col = 0
    Verifica1.CellBackColor = vbBlue: Verifica1.CellForeColor = vbWhite: Verifica1.CellAlignment = 4
    Verifica1.ColWidth(0) = 1200: Verifica1.CellFontBold = True: Verifica1.Text = "Mes"
    Verifica1.Col = 1
    Verifica1.CellBackColor = vbBlue: Verifica1.CellForeColor = vbWhite: Verifica1.CellAlignment = 4
    Verifica1.ColWidth(1) = 1200: Verifica1.CellFontBold = True: Verifica1.Text = "Registros"
    Verifica1.Col = 2:
    Verifica1.CellBackColor = vbBlue: Verifica1.CellForeColor = vbWhite: Verifica1.CellAlignment = 4
    Verifica1.ColWidth(2) = 1200: Verifica1.CellFontBold = True: Verifica1.Text = "Poliza"
    Verifica1.Col = 3
    Verifica1.CellBackColor = vbBlue: Verifica1.CellForeColor = vbWhite: Verifica1.CellAlignment = 4
    Verifica1.ColWidth(3) = 1200: Verifica1.CellFontBold = True: Verifica1.Text = "Estado"
End Sub


Private Sub EdCop_Click()
    Clipboard.Clear
   For i = Verifica1.Row To Verifica1.RowSel
      For F = Verifica1.Col To Verifica1.ColSel
            Clipboard.SetText Clipboard.GetText + Verifica1.TextMatrix(i, F) & Chr(9)
      Next F
      Clipboard.SetText Clipboard.GetText + Chr(13)
   Next i

End Sub

Private Sub Form_Load()
      AnaInicio
      Anactualizacion
End Sub
Sub Anactualizacion()
    Close 1: Open "Datos" For Random As 1 Len = Len(Datos)
    cm = LOF(1) / Len(Datos)
    Get 1, 1, Datos: nom_arch = Datos.No_arch
    Get 1, 13, Datos
    If Val(Datos.UltimoReg) > 0 Then
       ArchivoDatos = RTrim(nom_arch) + "13"
       
       Close 3: Open ArchivoDatos For Random As 3 Len = Len(oper)
       Dm = LOF(3) / Len(oper)
       If Dm > 0 Then
            For F = Dm To 1 Step -1: Get 3, F, oper
                If oper.identi = "A" Then pol_ver = Val(oper.CTA): F = 1
            Next F
       End If
       Close 3
       If Dm = 0 Then
            Kill ArchivoDatos
            Else
                        If Dm > Val(Datos.UltimoReg) Then Titulo = "" Else Titulo = ""
       End If
       Verifica1.AddItem RTrim(Mm(13)) & Chr(9) & Format(Datos.UltimoReg, "####0") & Chr(9) & Format(pol_ver, "####0") _
                         & Chr(9) & Titulo
       
       
    End If
    For r = 1 To 12
      Get 1, r, Datos
    If Val(Datos.UltimoReg) > 0 Then
       If r < 10 Then
            ArchivoDatos = RTrim(nom_arch) + "0" + LTrim(Str(r))
            Else
            ArchivoDatos = RTrim(nom_arch) + LTrim(Str(r))
       End If
       Close 3: Open ArchivoDatos For Random As 3 Len = Len(oper)
       Dm = LOF(3) / Len(oper)
       If Dm > 0 Then
          For F = Dm To 1 Step -1: Get 3, F, oper
              If oper.identi = "A" Then pol_ver = Val(oper.CTA): F = 1
          Next F
       End If
       Close 3
       If Dm = 0 Then
            Kill ArchivoDatos
            Else
            
            If Dm > Val(Datos.UltimoReg) Then
                Titulo = "FaltaAct"
                Else: Titulo = ""
            End If
       End If
       Verifica1.AddItem RTrim(Mm(r)) & Chr(9) & Format(Datos.UltimoReg, "####0") _
                         & Chr(9) & Format(pol_ver, "####0") & Chr(9) & Titulo
       
    End If
    Next r
    Close 1
     Form_Resize
   
End Sub

Private Sub Form_Resize()
     Verifica1.Height = Ana2.Height
     Verifica1.Width = Ana2.Width
End Sub


