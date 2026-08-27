VERSION 5.00
Object = "{5E9E78A0-531B-11CF-91F6-C2863C385E30}#1.0#0"; "msflxgrd.ocx"
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "comdlg32.ocx"
Object = "{831FDD16-0C5C-11D2-A9FC-0000F8754DA1}#2.0#0"; "mscomctl.ocx"
Begin VB.Form CHEQUES 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Cg Contabilidad General"
   ClientHeight    =   8745
   ClientLeft      =   150
   ClientTop       =   540
   ClientWidth     =   9480
   FillStyle       =   0  'Solid
   BeginProperty Font 
      Name            =   "MS Sans Serif"
      Size            =   9.75
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "CAPTURA.frx":0000
   KeyPreview      =   -1  'True
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   OLEDropMode     =   1  'Manual
   ScaleHeight     =   8745
   ScaleWidth      =   9480
   StartUpPosition =   2  'CenterScreen
   Begin MSComctlLib.ImageList ImageList4 
      Left            =   7440
      Top             =   7920
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      MaskColor       =   12632256
      _Version        =   393216
   End
   Begin MSComctlLib.ImageList ImageList3 
      Left            =   8640
      Top             =   7800
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      MaskColor       =   12632256
      _Version        =   393216
   End
   Begin MSComctlLib.ImageList ImageList1 
      Left            =   9000
      Top             =   7800
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      MaskColor       =   12632256
      _Version        =   393216
   End
   Begin MSComctlLib.Toolbar Toolbar1 
      Align           =   1  'Align Top
      Height          =   660
      Left            =   0
      TabIndex        =   21
      Top             =   0
      Width           =   9480
      _ExtentX        =   16722
      _ExtentY        =   1164
      ButtonWidth     =   609
      ButtonHeight    =   1005
      Appearance      =   1
      _Version        =   393216
      Begin MSComctlLib.Toolbar Toolbar4 
         Height          =   630
         Left            =   4320
         TabIndex        =   24
         Top             =   0
         Width           =   855
         _ExtentX        =   1508
         _ExtentY        =   1111
         ButtonWidth     =   609
         ButtonHeight    =   1005
         Appearance      =   1
         _Version        =   393216
      End
      Begin MSComctlLib.Toolbar Toolbar3 
         Height          =   630
         Left            =   2640
         TabIndex        =   23
         Top             =   0
         Width           =   1215
         _ExtentX        =   2143
         _ExtentY        =   1111
         ButtonWidth     =   609
         ButtonHeight    =   1005
         Appearance      =   1
         _Version        =   393216
      End
      Begin MSComctlLib.Toolbar Toolbar2 
         Height          =   630
         Left            =   1560
         TabIndex        =   22
         Top             =   0
         Width           =   495
         _ExtentX        =   873
         _ExtentY        =   1111
         ButtonWidth     =   609
         ButtonHeight    =   1005
         Appearance      =   1
         _Version        =   393216
      End
      Begin VB.Line Line2 
         BorderWidth     =   5
         X1              =   6240
         X2              =   0
         Y1              =   960
         Y2              =   960
      End
   End
   Begin MSComctlLib.ImageList ImageList2 
      Left            =   7320
      Top             =   7200
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      MaskColor       =   12632256
      _Version        =   393216
   End
   Begin VB.CheckBox Check2 
      Caption         =   "Costos"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   8040
      TabIndex        =   20
      Top             =   600
      Width           =   1215
   End
   Begin MSComDlg.CommonDialog FijarDir1 
      Left            =   8640
      Top             =   7200
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.TextBox Text3 
      Alignment       =   2  'Center
      BackColor       =   &H8000000B&
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   840
      TabIndex        =   17
      Top             =   600
      Width           =   615
   End
   Begin VB.TextBox Text7 
      Appearance      =   0  'Flat
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   285
      Left            =   7440
      TabIndex        =   15
      Top             =   960
      Width           =   4095
   End
   Begin VB.Frame Frame3 
      Caption         =   "No. de cheque :"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1215
      Left            =   7440
      TabIndex        =   9
      Top             =   5280
      Width           =   1455
      Begin VB.CheckBox Check1 
         Caption         =   "Imprimir"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   375
         Left            =   120
         TabIndex        =   10
         Top             =   480
         Width           =   975
      End
   End
   Begin MSComDlg.CommonDialog CommonDialog1 
      Left            =   8040
      Top             =   7200
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin VB.TextBox Text6 
      BackColor       =   &H8000000F&
      BorderStyle     =   0  'None
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      ForeColor       =   &H80000012&
      Height          =   255
      Left            =   120
      TabIndex        =   8
      Top             =   960
      Width           =   5415
   End
   Begin MSFlexGridLib.MSFlexGrid CHECAP 
      Height          =   3735
      Left            =   0
      TabIndex        =   7
      Top             =   1320
      Width           =   8895
      _ExtentX        =   15690
      _ExtentY        =   6588
      _Version        =   393216
      Rows            =   300
      Cols            =   10
      FixedCols       =   0
      BackColorFixed  =   65535
      BackColorBkg    =   -2147483644
      Enabled         =   -1  'True
      BorderStyle     =   0
      Appearance      =   0
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin VB.Frame Frame1 
      Caption         =   "Cheque :"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   2895
      Left            =   120
      TabIndex        =   0
      Top             =   5160
      Width           =   7095
      Begin VB.TextBox Text4 
         Appearance      =   0  'Flat
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   120
         TabIndex        =   12
         Top             =   2400
         Width           =   4815
      End
      Begin VB.TextBox Text5 
         Appearance      =   0  'Flat
         BackColor       =   &H80000009&
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         ForeColor       =   &H80000000&
         Height          =   285
         Left            =   5880
         TabIndex        =   11
         Top             =   2400
         Width           =   1095
      End
      Begin VB.TextBox Text2 
         Appearance      =   0  'Flat
         BackColor       =   &H8000000A&
         BorderStyle     =   0  'None
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   5400
         TabIndex        =   4
         Top             =   840
         Width           =   1575
      End
      Begin VB.TextBox Text1 
         Appearance      =   0  'Flat
         BackColor       =   &H8000000A&
         BorderStyle     =   0  'None
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   -1  'True
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   1320
         TabIndex        =   2
         Top             =   840
         Width           =   3375
      End
      Begin VB.Label Label6 
         Alignment       =   2  'Center
         Caption         =   "Número :"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   4920
         TabIndex        =   13
         Top             =   2400
         Width           =   855
      End
      Begin VB.Label Label7 
         BeginProperty Font 
            Name            =   "Arial"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   -1  'True
            Strikethrough   =   0   'False
         EndProperty
         Height          =   615
         Left            =   120
         TabIndex        =   6
         Top             =   1440
         Width           =   6855
      End
      Begin VB.Label Label5 
         Alignment       =   1  'Right Justify
         Caption         =   "Concepto :"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   120
         TabIndex        =   5
         Top             =   2160
         Width           =   975
      End
      Begin VB.Label Label4 
         Alignment       =   1  'Right Justify
         Caption         =   "$"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   4920
         TabIndex        =   3
         Top             =   840
         Width           =   255
      End
      Begin VB.Label Label3 
         Caption         =   "Beneficiario :"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   285
         Left            =   120
         TabIndex        =   1
         Top             =   840
         Width           =   975
      End
   End
   Begin VB.Label Label10 
      Caption         =   "Label10"
      Height          =   495
      Left            =   2520
      TabIndex        =   25
      Top             =   2760
      Width           =   4215
   End
   Begin VB.Label Label9 
      Alignment       =   2  'Center
      BackColor       =   &H00C0FFFF&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   -1  'True
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   6000
      TabIndex        =   19
      Top             =   600
      Width           =   1935
   End
   Begin VB.Label Label2 
      BackColor       =   &H8000000B&
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   1680
      TabIndex        =   18
      Top             =   600
      Width           =   3975
   End
   Begin VB.Label Label1 
      Caption         =   "Dia : "
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   120
      TabIndex        =   16
      Top             =   600
      Width           =   495
   End
   Begin VB.Label Label8 
      Alignment       =   1  'Right Justify
      Caption         =   "Concepto :  "
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   255
      Left            =   5640
      TabIndex        =   14
      Top             =   960
      Width           =   1335
   End
   Begin VB.Line Line1 
      BorderColor     =   &H80000004&
      BorderStyle     =   6  'Inside Solid
      BorderWidth     =   2
      DrawMode        =   7  'Invert
      X1              =   0
      X2              =   8880
      Y1              =   360
      Y2              =   360
   End
   Begin VB.Menu Arch 
      Caption         =   "&Archivo"
      Index           =   0
      Begin VB.Menu ArchCam 
         Caption         =   "&Cambio Subdirectorio"
      End
      Begin VB.Menu ArcGuar 
         Caption         =   "&Guardar Aplicación"
      End
      Begin VB.Menu ArcCost 
         Caption         =   "Di&rectorio de Costos"
      End
      Begin VB.Menu sep1 
         Caption         =   "-"
      End
      Begin VB.Menu archimp 
         Caption         =   "&Impresión"
         Begin VB.Menu impche 
            Caption         =   "&Cheque"
         End
         Begin VB.Menu ImpAjte 
            Caption         =   "&Ajustar cheque"
         End
      End
      Begin VB.Menu Sep2 
         Caption         =   "-"
      End
      Begin VB.Menu ArcVerif 
         Caption         =   "&Verificar Actualizaciones"
      End
      Begin VB.Menu ArcAct 
         Caption         =   "&Actualizar Saldos"
      End
      Begin VB.Menu ArcDesac 
         Caption         =   "&Desactualizar"
      End
      Begin VB.Menu Sepa 
         Caption         =   "-"
      End
      Begin VB.Menu ArchSal 
         Caption         =   "&Salida"
         Index           =   1
      End
   End
   Begin VB.Menu Cap 
      Caption         =   "&Captura"
      Begin VB.Menu CapDat 
         Caption         =   "&Datos"
      End
      Begin VB.Menu CapSep1 
         Caption         =   "-"
      End
      Begin VB.Menu CaPol 
         Caption         =   "&Polizas"
      End
      Begin VB.Menu CapSep2 
         Caption         =   "-"
      End
      Begin VB.Menu CapCh 
         Caption         =   "&Cheques"
      End
      Begin VB.Menu CapSep3 
         Caption         =   "-"
      End
      Begin VB.Menu CapOtrP 
         Caption         =   "&Otros Programas"
      End
   End
   Begin VB.Menu Edi 
      Caption         =   "&Edicion"
      Begin VB.Menu EdCop 
         Caption         =   "&Copiar"
         Shortcut        =   ^C
      End
      Begin VB.Menu Edsep1 
         Caption         =   "-"
      End
      Begin VB.Menu EdiAgrScta 
         Caption         =   "&Agregar subcta"
      End
      Begin VB.Menu Sep3 
         Caption         =   "-"
      End
      Begin VB.Menu EdiEliScta 
         Caption         =   "&Eliminar subcta"
      End
      Begin VB.Menu sep4 
         Caption         =   "-"
      End
      Begin VB.Menu editCta 
         Caption         =   "&Borrar Cuenta"
      End
      Begin VB.Menu sep8 
         Caption         =   "-"
      End
      Begin VB.Menu EdiAplic 
         Caption         =   "B&orrar aplicación"
      End
      Begin VB.Menu EditChe 
         Caption         =   "Bo&rrar cheque"
      End
   End
   Begin VB.Menu ver1 
      Caption         =   "&Ver"
      Index           =   0
      Begin VB.Menu verctas 
         Caption         =   "&Cuentas"
         Index           =   1
      End
      Begin VB.Menu sep5 
         Caption         =   "-"
      End
      Begin VB.Menu VerSctas 
         Caption         =   "&Subcuentas"
         Index           =   2
      End
      Begin VB.Menu sep9 
         Caption         =   "-"
      End
      Begin VB.Menu VerSum 
         Caption         =   "S&umas"
      End
      Begin VB.Menu Sep10 
         Caption         =   "-"
      End
      Begin VB.Menu Verpol 
         Caption         =   "Polizas"
      End
      Begin VB.Menu sep12 
         Caption         =   "-"
      End
      Begin VB.Menu VerAxMay 
         Caption         =   "&Auxiliar de Mayor"
      End
      Begin VB.Menu VerSep1 
         Caption         =   "-"
      End
      Begin VB.Menu VerEst 
         Caption         =   "Estados Financieros"
         Visible         =   0   'False
      End
   End
   Begin VB.Menu me 
      Caption         =   "&Mes"
      Index           =   0
      Begin VB.Menu mesinc 
         Caption         =   "&Incorporación"
         Enabled         =   0   'False
      End
      Begin VB.Menu sep7 
         Caption         =   "-"
      End
      Begin VB.Menu MeEne 
         Caption         =   "&Enero"
         Index           =   1
      End
      Begin VB.Menu MeFeb 
         Caption         =   "&Febrero"
         Index           =   2
      End
      Begin VB.Menu MeMar 
         Caption         =   "&Marzo"
         Index           =   3
      End
      Begin VB.Menu MeAbr 
         Caption         =   "&Abril"
         Index           =   4
      End
      Begin VB.Menu MeMay 
         Caption         =   "Ma&yo"
         Index           =   5
      End
      Begin VB.Menu MeJun 
         Caption         =   "&Junio"
         Index           =   6
      End
      Begin VB.Menu MeJul 
         Caption         =   "J&ulio"
         Index           =   7
      End
      Begin VB.Menu MeAgo 
         Caption         =   "A&gosto"
         Index           =   8
      End
      Begin VB.Menu MeSep 
         Caption         =   "&Septiembre"
         Index           =   9
      End
      Begin VB.Menu MeOct 
         Caption         =   "&Octubre"
         Index           =   10
      End
      Begin VB.Menu MeNov 
         Caption         =   "&Noviembre"
         Index           =   11
      End
      Begin VB.Menu sep6 
         Caption         =   "-"
      End
      Begin VB.Menu MeDic 
         Caption         =   "&Diciembre"
         Index           =   12
      End
   End
   Begin VB.Menu Ay 
      Caption         =   "A&yuda"
      HelpContextID   =   1000
      NegotiatePosition=   3  'Right
      Begin VB.Menu AyuInd 
         Caption         =   "&Indice"
      End
   End
End
Attribute VB_Name = "CHEQUES"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Dim Archivo As String, valida As Integer, nom_arch
Dim impor_te As Currency, Sal_do As Currency, No_SeModifica As Integer
Dim ult_scta As Integer, c_ambiar As Integer, Ok_che
Dim suma_de As Currency, suma_ha As Currency, Arch_act

Sub recupera()
    Select Case CHECAP.TextMatrix(CHECAP.Row - 1, 9)
        Case "B"
            trscta.refer = CHECAP.Row - 1
            trcta.inicia = CHECAP.TextMatrix(trscta.refer, 7)
            trcta.termina = CHECAP.TextMatrix(trscta.refer, 8)
        Case "C"
            trscta.refer = CHECAP.TextMatrix(CHECAP.Row - 1, 7)
            trcta.inicia = CHECAP.TextMatrix(trscta.refer, 7)
            trcta.termina = CHECAP.TextMatrix(trscta.refer, 8)
    End Select
End Sub

Sub aplicacion()
    oper.CTA = String(6 - Len(Str(ultimo.poliza)), " ") + Str(ultimo.poliza)
    If ultimo.TipoCap = 0 Then
        oper.descr = LTrim(RTrim(Text5.Text)) + " " + Left(Text1.Text, 20) + " " + Left(Text4.Text, 8)
    Else
        oper.descr = RTrim(Text7.Text)
    End If
    
    oper.identi = "A"
    oper.fe = LTrim(RTrim(Text3.Text))
    oper.impte = ""
    oper.real = ""
    fin_oper = fin_oper + 1
    Put 3, fin_oper, oper
  
    For i = 1 To CHECAP.Rows - 1
        Select Case CHECAP.TextMatrix(i, 9)
            Case "B"
                oper.CTA = String(6 - Len(Str(CHECAP.TextMatrix(i, 0))), " ") + Str(CHECAP.TextMatrix(i, 0))
                oper.descr = ""
                oper.fe = ""
                If CHECAP.TextMatrix(i, 5) = "" Then
                    impo_rte = CHECAP.TextMatrix(i, 4)
                Else
                    impo_rte = CHECAP.TextMatrix(i, 5)
                End If
                oper.identi = CHECAP.TextMatrix(i, 9)
                oper.impte = Str(impo_rte)
                oper.real = CHECAP.TextMatrix(i, 6)
                fin_oper = fin_oper + 1
                Put 3, fin_oper, oper
            Case "C"
                oper.CTA = String(6 - Len(Str(CHECAP.TextMatrix(i, 6))), " ") + Str(CHECAP.TextMatrix(i, 6))
                If ultimo.TipoCap = 0 Then
                    oper.descr = LTrim(RTrim(Text5.Text)) + " " + Left(Text1.Text, 20) + " " + Left(Text4.Text, 8)
                Else
                    oper.descr = RTrim(CHECAP.TextMatrix(i, 10))
                End If
                oper.fe = ""
                impo_rte = CHECAP.TextMatrix(i, 3)
                oper.identi = CHECAP.TextMatrix(i, 9)
                oper.impte = Str(impo_rte)
                oper.real = CHECAP.TextMatrix(i, 1)
                fin_oper = fin_oper + 1
                Put 3, fin_oper, oper
        End Select
    Next i
   EditChe_Click
   EdiAplic_Click
   Close 3
          
End Sub
Sub cam_saldo()
    If CHECAP.TextMatrix(trscta.refer, 4) <> "" Or CHECAP.TextMatrix(trscta.refer, 5) <> "" Then
        If CHECAP.TextMatrix(trscta.refer, 5) = "" Then
            Sal_do = CHECAP.TextMatrix(trscta.refer, 4)
        Else
            Sal_do = CHECAP.TextMatrix(trscta.refer, 5)
        End If
            
        If valcelant = "" Then valcelant = 0
        If c_ambiar = 1 Then Sal_do = Sal_do - valcelant: Rem ultimo.renglon = ultimo.renglon - 1
            
        Sal_do = Sal_do + impor_te
            
        If Sal_do > 0 Then
            CHECAP.TextMatrix(trscta.refer, 4) = Format(Sal_do, z1)
            CHECAP.TextMatrix(trscta.refer, 5) = ""
            Alarma.Imt = Sal_do
            VerSumas
        Else
            CHECAP.TextMatrix(trscta.refer, 5) = Format(Sal_do, z1)
            CHECAP.TextMatrix(trscta.refer, 4) = ""
            Alarma.Imt = Sal_do
            VerSumas
        End If
    Else
        If impor_te > 0 Then
            CHECAP.TextMatrix(trscta.refer, 4) = Format(impor_te, z1)
            CHECAP.TextMatrix(trscta.refer, 5) = ""
            Alarma.Imt = impor_te
            VerSumas
        Else
            CHECAP.TextMatrix(trscta.refer, 5) = Format(impor_te, z1)
            CHECAP.TextMatrix(trscta.refer, 4) = ""
            Alarma.Imt = impor_te
            VerSumas
        End If
    End If
End Sub
Sub VerSumas()
   suma_de = 0: suma_ha = 0: Ok_che = 0
   
    For i = 1 To ultimo.renglon
        If CHECAP.TextMatrix(i, 4) <> "" Then
            suma_de = suma_de + CHECAP.TextMatrix(i, 4)
        End If
        If CHECAP.TextMatrix(i, 5) <> "" Then
            suma_ha = suma_ha + CHECAP.TextMatrix(i, 5)
        End If
    Next i
    CHECAP.TextMatrix(0, 4) = Format(suma_de, "###,###,##0.00")
    CHECAP.TextMatrix(0, 5) = Format(suma_ha, "###,###,##0.00")
End Sub

Sub rapidin()
    SendKeys "{bs}"
End Sub
Sub depura(elemento As Integer, valida)
    If elemento > 57 Then
        MsgBox "Solo se aceptan valores numericos"
        valida = 1
    End If
End Sub

Sub inicio()
Dim checar
On Error GoTo saltalo
Open (Ruta_Acceso_Contr + "\Gcont.Arr") For Random As 3 Len = Len(SCont)
Get 3, 1, SCont
    
    If Left(SCont.guarda, 1) <= " " Then
        ChDrive ("C:\")
    Else
    
        If Left(SCont.guarda, 1) <> "C" Then
            ChDrive Left(SCont.guarda, 1)
        End If
            ChDir Trim(SCont.guarda)
        Get 3, 2, SCont: Dir_Costos = Trim(SCont.guarda)
        Get 3, 1, SCont
        Close 3
        Close #1
        
        Archivo = "DATOS"
        Open Archivo For Random As #1 Len = Len(Datos)
        cm = LOF(1) / Len(Datos)
        Get 1, 1, Datos
        checar = Trim(Datos.No_arch)
        
        If (checar <> "COS") Then
            MsgBox "Actualmente estás en el Directorio " + Trim(SCont.guarda) + " Recuerda que sólo puedas capturar costos"

            CHECAP.Enabled = False
            CHECAP.Visible = False
            Label10.Visible = True
            Label10.ForeColor = vbRed
            Label10.Caption = "No estas en un directorio de Costos"

        Else
            CHEQUES.CHECAP.Enabled = True
            EXCAP.ExCp.Enabled = True
            CHECAP.Visible = True
            Label10.Visible = False
        End If
        CHEQUES.Caption = ""
    End If
saltalo:
            
End Sub
Sub sigpaso()
    If cm < 1 Then
        MsgBox "No Existe Datos de Contabilidad Cambie subdirectorio "
        Close
    Else
        Get 1, 1, Datos
        Label2.BackColor = vbYellow
        m_m = 1
        Label2.Caption = "de " + RTrim(Mm(m_m)) + " de  " + Datos.a_o
        CHEQUES.Caption = Mid(Datos.D1, 1, 32) + "  Captura de cheques"
        ultimo.texto = RTrim(Datos.No_arch)
    End If
End Sub
Sub Actualizacion()
   Close 1
   Open "Datos" For Random As 1 Len = Len(Datos)
   Get 1, 1, Datos
   If Datos.No_arch = "" Then
        Archivo = InputBox("Teclee el nombre del archivo de datos ")
        If Len(Archivo) > 6 Then
            MsgBox "Nombre no valido", vbCritical
            Exit Sub
            Else
            Datos.No_arch = Archivo
            Put 1, 1, Datos
        End If
    End If
On Error GoTo Errhandler
    CommonDialog1.Flags = cdlOFNHideReadOnly + cdlOFNNoChangeDir
    MIDIR = CurDir
    MIDIR = RTrim(MIDIR)
    If Right(MIDIR, 1) = "\" Then
        MIDIR = Left(MIDIR, Len(MIDIR) - 1)
    End If
    CommonDialog1.InitDir = MIDIR
    Datos.No_arch = RTrim(Datos.No_arch)
    CommonDialog1.FileName = MIDIR + "\" + RTrim(Datos.No_arch) + "*.*"
    anuncio = ""
    anuncio = "Archivos de Operaciones (" + RTrim(Datos.No_arch) + "*.*)|" + RTrim(Datos.No_arch) + "*.*|Todos los archivos (*.*)|*.*"
    CommonDialog1.Filter = anuncio
    CommonDialog1.ShowOpen
    donde = Len(RTrim(Datos.No_arch)) + 1
    Arch_act = RTrim(CommonDialog1.FileTitle)
    Mes_Act = 0
    For i = 1 To Len(Arch_act)
        If (Mid(Arch_act, i, 1) >= Chr(48)) And (Mid(Arch_act, i, 1)) <= Chr(57) Then
            Mes_Act = Val(Right(RTrim(Arch_act), 2))
            If (Mid(Arch_act, i + 2, 1)) = "." Then
                MsgBox "Archivo no Valido ", vbCritical
            Exit Sub
            End If
            Exit For
        End If
    Next i
    GoTo SalidaBien
Errhandler:
    Arch_act = ""
    Mes_Act = 0
SalidaBien:
End Sub
Private Sub ArcAct_Click()
    Actualizacion
    If (Mes_Act > 0) And (Mes_Act < 14) Then
        Get 1, Mes_Act, Datos
        rgtro = Val(Datos.UltimoReg)
        Close 12
        Open Arch_act For Random As 12 Len = Len(oper)
        Dm = LOF(12) / Len(oper)
        tope = Val(Datos.UltimoReg)
        If rgtro >= Dm Then
            MsgBox RTrim(Arch_act) + " ya esta Actualizado ", vbCritical, "Actualizacion de Saldos"
            Close 1, 12
        Else
            ultimo.num = 2
            ultimo.ubi = tope + 1
            Actual.Show 1, Me
            ultimo.num = 0
            ultimo.ubi = 0
            Mes_Act = 0
        End If
    End If
End Sub

Private Sub ArcCost_Click()
  Dim Mi_ent As String
  mi_entr = ultimo.texto: Rem ultimo.texto = ""
  Open Ruta_Acceso_Contr + "\Gcont.Arr" For Random As 3 Len = Len(SCont)
  Get 3, 2, SCont
  Entrada.texto.Text = Trim(SCont.guarda)
  Entrada.Caption = "Cg-Contabilidad"
  Entrada.etiqueta = "Ubicacion Directorio Costos"
  Entrada.Show 1
  
    If ultimo.texto <> "" Then
        If Right(ultimo.texto, 1) <> "\" Then
            ultimo.texto = ultimo.texto + "\"
        End If
        SCont.guarda = ultimo.texto
    End If
    
   ultimo.texto = Mi_ent
   
    If SCont.guarda <> "" Then
        Dir_Costos = Trim(SCont.guarda)
        Mi_ent = Dir(Dir_Costos)
        If Mi_ent <> "" Then
            Put 3, 2, SCont.guarda
            Close
        Else
            MsgBox "NO Existe el directorio", vbCritical
            Close
        End If
    End If
End Sub
Private Sub ArcDesac_Click()
    Actualizacion
    If (Mes_Act > 0) And (Mes_Act < 14) Then
        Get 1, Mes_Act, Datos
        rgtro = Val(Datos.UltimoReg)
        Close 12
        Open Arch_act For Random As 12 Len = Len(oper)
        Dm = LOF(12) / Len(oper)
        tope = Val(Datos.UltimoReg)
        If rgtro <> Dm Then
            MsgBox RTrim(Arch_act) + " No es posible DesActualizar ", vbCritical, "Actualizacion de Saldos"
            Close 1, 12
            Else
            ultimo.num = 3
            ultimo.ubi = 1
            Actual.Show 1, Me
            ultimo.num = 0
            ultimo.ubi = 0
            Mes_Act = 0
        End If
    End If
End Sub
Sub VeriFicar_Antes_de_Guardar()
Dim R8 As Long, F8 As Long, Suma1 As Currency, ImporteCta As Currency
Dim AVISO, RenCta As Integer, Ini_cio As Integer, Fin_al As Integer
   Rem Print REDA$: G = 1: RenCta = 0: ColCta = 0: ImporteCta = 0
   Suma1 = 0: ImporteCta = 0
   For F8 = 1 To ultimo.renglon: R8 = F8
           
           Rem Get 1, F8, oper: Rem 1 ES OPER 2 ES CATMAY 3 ES CATAUX
           Select Case CHECAP.TextMatrix(F8, 9)
               Case "A"
                   suma = 0
               Case "B"
               If (Suma1 <> ImporteCta) Then
                      CHECAP.Row = RenCta: CHECAP.Col = ColCta
                      CHECAP.CellBackColor = vbGreen
               End If
                Suma1 = 0
                  If IsNumeric(CHECAP.TextMatrix(F8, 4)) Then
                            ImporteCta = CHECAP.TextMatrix(F8, 4)
                            Else
                            ImporteCta = CHECAP.TextMatrix(F8, 5)
                  End If
                    suma = suma + ImporteCta
                   Ini_cio = CHECAP.TextMatrix(F8, 7): Fi_nal = CHECAP.TextMatrix(F8, 8)
                   RenCta = F8
               Case "C"
                   
                   SUBCTA = CHECAP.TextMatrix(F8, 6)
                   Suma1 = Suma1 + CHECAP.TextMatrix(F8, 3)
                   
                  If (SUBCTA >= Ini_cio) And (SUBCTA <= Fin_al) Then
                           'SUMA1 = (SUMA1 + Val(OPER.Imp))
                         Else
                         CHECAP.Row = F8
                         CHECAP.Col = 1: CHECAP.CellBackColor = vbYellow
                  End If
                                        
          End Select
           
   Next F8
   If suma <> 0 Then
                  AVISO = "" & Chr(9) & "" & Chr(9) & "" & Chr(9) & "LAS SUMAS NO SON IGUALES" & "" & Chr(9) & "" & Chr(9) & _
                                Format(suma, "#,##0.00;-#,##0.00")
                  CHECAP.TextMatrix((F8), 2) = "LAS SUMAS NO SON IGUALES" & Chr(9) & "" & Chr(9) & _
                                Format(suma, "#,##0.00;-#,##0.00")
                  CHECAP.Row = (F8): CHECAP.Col = 2: CHECAP.CellBackColor = vbMagenta
   End If
   If (Suma1 <> ImporteCta) Then
                      CHECAP.Row = RenCta: CHECAP.Col = ColCta
                      CHECAP.CellBackColor = vbGreen
   End If

   suma = 0: Suma1 = 0: SUMA2 = 0
    




End Sub
Private Sub ArcGuar_Click()
VeriFicar_Antes_de_Guardar
If ultimo.renglon <= 3 Then
       MsgBox "No se puede archivar la aplicación", vbCritical, "Captura de cheques"
       Exit Sub
End If
Select Case ultimo.TipoCap
 Rem Se Trata de Aplicar Cheques  *********************************
 Case 0
 If (ultimo.Impresion = 0) And (ultimo.TipoCap = 0) Then
            MsgBox "El cheque no se ha impreso ": Exit Sub
 End If
  inicio
  archivooper
  Open nom_arch For Random As 3 Len = Len(oper)
  fin_oper = LOF(3) / Len(oper)
  ultimo.poliza = 0
  If fin_oper <= 0 Then
        ultimo.poliza = 1
        Else
        For i = fin_oper To 1 Step -1
               Get 3, i, oper
              If oper.identi = "A" Then
                  ultimo.poliza = Val(oper.CTA) + 1
                  Label9.Caption = "Poliza No. " + Str(ultimo.poliza)
                  Exit For
                  
              End If
        Next i
    End If
    aplicacion
   ultimo.poliza = 0
 Rem Aplicacion Polizas     ****************************************
   Case 1
     Close 3
     Open nom_arch For Random As 3 Len = Len(oper)
     fin_oper = LOF(3) / Len(oper)
     Ok_che = 0
     verificar 0, 0, Ok_che
     If Ok_che = 1 Then
       ultimo.poliza = 0
  If fin_oper <= 0 Then
        ultimo.poliza = 1
        Else
        For i = fin_oper To 1 Step -1
               Get 3, i, oper
              If oper.identi = "A" Then
                  ultimo.poliza = Val(oper.CTA) + 1
                  Label9.Caption = "Poliza No. " + Str(ultimo.poliza)
                  Exit For
                  
              End If
        Next i
    End If
        aplicacion
        ultimo.poliza = ultimo.poliza + 1
        Label9.Caption = "Poliza No. " + Str(ultimo.poliza)
     End If
     Close 3
  End Select
  
  End Sub
  Sub Limpiar()
     verct_a = 0
     trcta.Clave = 0: trcta.donde = 0: trcta.inicia = 0
     trcta.nombre = "": trcta.num = 0: trcta.termina = 0
     ultimo.renglon = 0

  End Sub
  Sub archivooper()
    If RTrim(ultimo.texto) <= " " Then
      Entrada.texto.Text = ""
      Entrada.Caption = "Captura de cheques "
      Entrada.etiqueta = "No existe nombre de archivo de operaciones" & Chr(13) & Chr(10) & "Use maximo 6 caracteres "
      Entrada.texto.MaxLength = 6
      Entrada.texto.Width = 180 * 6
      Entrada.Show 1
      Datos.No_arch = ultimo.texto
      If RTrim(ultimo.texto) = "" Then Exit Sub
      Put 1, 1, Datos
  End If
  
  If m_m < 10 Then
    nom_arch = UCase(RTrim(ultimo.texto)) + "0" + LTrim(Str(m_m))
    Else
    nom_arch = UCase(RTrim(ultimo.texto)) + LTrim(Str(m_m))
  End If
  
  End Sub
Sub localizarpoliza()
   On Error GoTo manejolocalizar
   archivooper
   
   Open nom_arch For Random As 3 Len = Len(oper)
  fin_oper = LOF(3) / Len(oper)
  ultimo.poliza = 0
  If fin_oper <= 0 Then
        ultimo.poliza = 1
        Label9.Caption = "Poliza No." + Str(ultimo.poliza)
        Else
        For i = fin_oper To 1 Step -1
               Get 3, i, oper
              If oper.identi = "A" Then
                  
                  ultimo.poliza = Val(oper.CTA) + 1
                  Label9.Caption = "Poliza No. " + Str(ultimo.poliza)
                  
                  Exit For
                  
              End If
        Next i
    End If
manejolocalizar:
    
    Close 3
    Limpiar
End Sub
Private Sub ArchCam_Click()
    Close #1
    MientraS = ""
On Err GoTo Errhandler
    MIDIR = CurDir
    MIDIR = RTrim(MIDIR)
    If Right(MIDIR, 1) = "\" Then
        MIDIR = Left(MIDIR, Len(MIDIR) - 1)
    End If
    FijarDir1.InitDir = MIDIR
    FijarDir1.Flags = cdlOFNHideReadOnly
    FijarDir1.Filter = "Archivos de Nomina(Dat*.*)|Dat*.*"
    FijarDir1.ShowOpen
    
    If FijarDir1.FileName <> "" Then
        For i = 1 To Len(FijarDir1.FileName)
                If Mid(FijarDir1.FileName, i, 1) = "\" Then tope = i
        Next i
        MientraS = Mid(FijarDir1.FileName, 1, tope)
        
        ChDir MientraS
        
        Close 3
        Open Ruta_Acceso_Contr + "\Gcont.Arr" For Random As 3 Len = Len(SCont)
        SCont.guarda = MientraS
        Put 3, 1, SCont
        
        Close 3
        cm = 0
        inicio
        sigpaso
        MeEne_Click 1
    End If
Errhandler:
End Sub


Private Sub ArchSal_Click(Index As Integer)
   If ultimo.renglon > 1 And ultimo.poliza = 0 Then
      mensaje = "Va a salir sin archivar la poliza "
      respuesta = MsgBox(mensaje, vbYesNo + vbCritical + vbDefaultButton2, "Captura de datos")
      If respuesta = vbYes Then
          Close
          End
      End If
      Else
        Close
        End
        Unload CHEQUES
        
   End If
   End Sub

Sub verificar(suma_de, suma_ha, Ok_che)
   suma_de = 0: suma_ha = 0: Ok_che = 0
   If ultimo.TipoCap = 1 Then Ok_che = 1
   For i = 1 To ultimo.renglon
      If CHECAP.TextMatrix(i, 4) <> "" Then suma_de = suma_de + CHECAP.TextMatrix(i, 4)
      If CHECAP.TextMatrix(i, 5) <> "" Then
                suma_ha = suma_ha + CHECAP.TextMatrix(i, 5)
                If Text2.Text = "" Then
                  Rem  nada
                  Else
                  If Text2.Text = (CHECAP.TextMatrix(i, 5) * -1) Then Ok_che = 1
               End If
      End If
   Next i
     CHECAP.TextMatrix(ultimo.renglon + 1, 2) = "    Sumas "
     CHECAP.TextMatrix(ultimo.renglon + 1, 4) = Format(suma_de, z1)
     CHECAP.TextMatrix(ultimo.renglon + 1, 5) = Format(suma_ha, z1)
     If CCur(suma_de + suma_ha) <> 0 Then Ok_che = 0
     
   If Ok_che = 0 Then
       MsgBox "El Importe del cheque no es correcto o las sumas no son iguales"
       CHECAP.TextMatrix(ultimo.renglon + 1, 2) = ""
       CHECAP.TextMatrix(ultimo.renglon + 1, 4) = ""
       CHECAP.TextMatrix(ultimo.renglon + 1, 5) = ""
       CHECAP.Row = ultimo.renglon: CHECAP.Col = 2: CHECAP.CellBackColor = vbWhite
    End If
End Sub
Sub verifica_edicion()
     No_SeModifica = 1
     If CHECAP.TextMatrix(CHECAP.Row, 7) <> 0 Then
          No_SeModifica = 1
          Else
          No_SeModifica = 0
     End If
     
End Sub


Private Sub ArcVerif_Click()
    Ana2.Show 1
End Sub

Private Sub AyuInd_Click()
   CommonDialog1.HelpFile = Ruta_Acceso + "\payuda2.hlp"
      CommonDialog1.HelpCommand = cdlHelpSetContents
      CommonDialog1.ShowHelp   ' Presentar el contenido de la Ayuda de
                               ' Visual Basic.
End Sub

Private Sub CapCh_Click()

   CHEQUES.Caption = CHEQUES.Caption + "Captura Cheques "
   mesinc.Enabled = False
   ultimo.TipoCap = 0
    CHEQUES.Refresh
    CHEQUES.Height = 9520
    CHEQUES.Width = 9330
    CHECAP.Clear
    CHECAP.Cols = 10
    CHECAP.Height = 3735
    CHECAP.Width = 8895
    Frame1.Visible = True
    Label8.Visible = False
    Text7.Visible = False
    Label9.Visible = False
    Frame3.Visible = True
   Text3.SetFocus
End Sub

Private Sub CapDat_Click()
    CapDatos.Show 1
    
End Sub

Private Sub CaPol_Click()
    localizarpoliza
    mesinc.Enabled = True
    Frame1.Visible = False
    Label8.Visible = True
    Text7.Visible = True
    Frame3.Visible = False
    Label9.Visible = True
    CHEQUES.Refresh
    CHEQUES.Caption = CHEQUES.Caption + "Captura polizas"
    Label9.Caption = "Poliza No. " + Str(ultimo.poliza)
    CHECAP.Cols = 11
    CHECAP.Row = 0: CHECAP.Col = 10
    CHECAP.ColWidth(10) = 3200: CHECAP.CellFontBold = True
    CHECAP.CellAlignment = 3: CHECAP.Text = "REDACCION"
    CHEQUES.Width = 12100
    CHECAP.Height = ScaleHeight * 0.75
    CHECAP.Width = ScaleWidth * 0.98
    CHEQUES.Caption = RTrim(Datos.D1) + " Captura de Polizas "
    ultimo.TipoCap = 1
    Text3.SetFocus
End Sub


Private Sub CapOtrP_Click()
   CHECAP.Clear
   EXCAP.Show 1
End Sub

Private Sub EdCop_Click()
   Clipboard.Clear
   For i = CHECAP.Row To CHECAP.RowSel
      For F = CHECAP.Col To CHECAP.ColSel
            Clipboard.SetText Clipboard.GetText + CHECAP.TextMatrix(i, F) & Chr(9)
      Next F
      Clipboard.SetText Clipboard.GetText + Chr(13)
   Next i

End Sub

Private Sub EdiAgrScta_Click()
   On Error GoTo saleagr
   If (CHECAP.TextMatrix(CHECAP.Row, 9) = "C") Then
       If CHECAP.TextMatrix(CHECAP.Row, 7) <> "" Then
          CHECAP_LeaveCell
          trscta.refer = CHECAP.TextMatrix(CHECAP.Row, 7)
          trcta.inicia = CHECAP.TextMatrix(trscta.refer, 7)
          trcta.termina = CHECAP.TextMatrix(trscta.refer, 8)
          CHECAP.AddItem "", CHECAP.Row: ultimo.renglon = ultimo.renglon + 1
          CHECAP_LeaveCell
          CHECAP_EnterCell
          cambiar = 0
            For r = CHECAP.Row + 1 To CHECAP.Rows - 1
              If (CHECAP.TextMatrix(r, 9) = "B") Then cambiar = 1
                 If (CHECAP.TextMatrix(r, 9) = "C") And (cambiar = 1) Then
                    comodin = CHECAP.TextMatrix(r, 7) + 1
                    CHECAP.TextMatrix(r, 7) = comodin
                 End If
            Next r
            cambiar = 0
            CHECAP_LeaveCell
            CHECAP_EnterCell
       End If
   End If
saleagr:
End Sub

Private Sub EdiAplic_Click()
    CHECAP.Clear
    CHECAP.Row = 0
    CHECAP.Col = 0: CHECAP.ColWidth(0) = 600: CHECAP.CellAlignment = 4: CHECAP.Text = "Cuenta"
    CHECAP.Col = 1: CHECAP.ColWidth(1) = 600:  CHECAP.CellAlignment = 4: CHECAP.Text = "SubCta"
    CHECAP.Col = 2: CHECAP.ColWidth(2) = 3350:  CHECAP.CellAlignment = 4: CHECAP.Text = "Nombre"
    CHECAP.Col = 3: CHECAP.ColWidth(3) = 1200:  CHECAP.CellAlignment = 4: CHECAP.Text = "Parcial"
    CHECAP.Col = 4: CHECAP.ColWidth(4) = 1100:  CHECAP.CellAlignment = 4: CHECAP.Text = "Debe"
    CHECAP.Col = 5: CHECAP.ColWidth(5) = 1100:  CHECAP.CellAlignment = 4: CHECAP.Text = "Haber"
    CHECAP.Col = 6: CHECAP.ColWidth(6) = 80
    CHECAP.Col = 7: CHECAP.ColWidth(7) = 80
    CHECAP.Col = 8: CHECAP.ColWidth(8) = 80
    CHECAP.Col = 9: CHECAP.ColWidth(9) = 80
    CHECAP.Row = 1:
    trcta.Clave = 0: trcta.donde = 0: trcta.inicia = 0
    trcta.nombre = "": trcta.num = 0: trcta.termina = 0
    ultimo.renglon = 0: Alarma.Cos = 0
End Sub

Private Sub EdiEliScta_Click()
     On Error GoTo saledit
    If (CHECAP.TextMatrix(CHECAP.Row, 9) = "C") Then
        impor_te = CHECAP.TextMatrix(CHECAP.Row, 3)
        trscta.refer = CHECAP.TextMatrix(CHECAP.Row, 7)
        If (CHECAP.TextMatrix(CHECAP.Row - 1, 9) = "B") And (CHECAP.TextMatrix(CHECAP.Row + 1, 9) <> "C") Then
                MsgBox "Es necesario borrar la cuenta": Exit Sub
        End If
            If CHECAP.TextMatrix(trscta.refer, 4) <> "" Then
                Sal_do = CHECAP.TextMatrix(trscta.refer, 4) - impor_te
                Else
                Sal_do = CHECAP.TextMatrix(trscta.refer, 5) - impor_te
            End If
            If Sal_do > 0 Then
                CHECAP.TextMatrix(trscta.refer, 4) = Format(Sal_do, z1)
                Else
                CHECAP.TextMatrix(trscta.refer, 5) = Format(Sal_do, z1)
            End If
            CHECAP.RemoveItem CHECAP.Row
            ultimo.renglon = ultimo.renglon - 1
            CHECAP_LeaveCell
            CHECAP_EnterCell
            cambiar = 0
            For r = CHECAP.Row + 1 To CHECAP.Rows - 1
              If (CHECAP.TextMatrix(r, 9) = "B") Then cambiar = 1: comodin = r: Rem comodin = CHECAP.TextMatrix(r, 7)
                 If (CHECAP.TextMatrix(r, 9) = "C") And (cambiar = 1) Then
                    CHECAP.TextMatrix(r, 7) = comodin
                 End If
            Next r
            cambiar = 0
    End If
saledit:



End Sub

Private Sub editCta_Click()
    CamBio = CHECAP.Row
    If CHECAP.TextMatrix(CamBio, 9) = "B" Then
        CHECAP.RemoveItem CHECAP.Row
        ultimo.renglon = ultimo.renglon - 1
        Do Until (CamBio <> CHECAP.TextMatrix(CHECAP.Row, 7)) Or (CHECAP.TextMatrix(CHECAP.Row, 9) <> "C")
         ultimo.renglon = ultimo.renglon - 1
         CHECAP.RemoveItem CHECAP.Row
        Loop
        For r = CHECAP.Row To CHECAP.Rows - 1
              If (CHECAP.TextMatrix(r, 9) = "B") Then cambiar = 1: comodin = CHECAP.Row
                 If (CHECAP.TextMatrix(r, 9) = "C") And (cambiar = 1) Then
                            CHECAP.TextMatrix(r, 7) = comodin
                 End If
        Next r
        cambiar = 0
        trcta.inicia = 0
        If ultimo.renglon < 1 Then ultimo.renglon = 1
        
    End If
End Sub

Private Sub EditChe_Click()
     Text1.Text = ""
     Text2.Text = ""
     Text4.Text = ""
     Text5.Text = ""
     Label7.Caption = ""
     If ultimo.TipoCap = 1 Then Text7.Text = ""
End Sub

Private Sub Form_Load()
    Dim imgX As ListImage
    Dim imgY As ListImage
    Dim imgZ As ListImage
    Dim imgW As ListImage
    MiArchivo = Dir("C:\GconTA", vbDirectory)
    Rem ******   Verifica que Exista de controles *****
    If MiArchivo = "" Then
       Rem respuesta = MsgBox("No existe el Subdirectorio Controles desea crearlo ", vbYesNo, "Contabilidad General ")
       Rem If respuesta = vbYes Then
              MkDir "C:\GconTA"
       Rem End If
    End If
    Ruta_Acceso_Contr = "C:\GconTA"
    Ruta_Acceso = App.Path
    'Toolbar1.Style = tbrFlat
    'Toolbar2.Style = tbrFlat
    'Toolbar3.Style = tbrFlat
    'Toolbar4.Style = tbrFlat
    'Toolbar2.Align = 2
    ' Carga imágenes en el control ImageList.
    Label10.Visible = False
    Set imgX = ImageList1.ListImages. _
    Add(, "Cambiar", LoadPicture(Ruta_Acceso + "\open.bmp"))
    Set imgX = ImageList1.ListImages. _
        Add(, "Polizas", LoadPicture(Ruta_Acceso + "\note12.ico"))
    Set imgX = ImageList1.ListImages. _
    Add(, "guardar", LoadPicture(Ruta_Acceso + "\save.bmp"))
    Toolbar1.ImageList = ImageList1
    Set imgY = ImageList2.ListImages. _
    Add(, "Imprimir", LoadPicture(Ruta_Acceso + "\Print.bmp"))
    Set imgZ = ImageList3.ListImages. _
    Add(, "Borrcta", LoadPicture(Ruta_Acceso + "\borrcta.bmp"))
    Set imgZ = ImageList3.ListImages. _
    Add(, "Borrscta", LoadPicture(Ruta_Acceso + "\borrscta.bmp"))
    Set imgZ = ImageList3.ListImages. _
    Add(, "Insecta", LoadPicture(Ruta_Acceso + "\inscta.bmp"))
    Set imgW = ImageList4.ListImages. _
    Add(, "CatCta", LoadPicture(Ruta_Acceso + "\CatCta.bmp"))
    Set imgW = ImageList4.ListImages. _
    Add(, "CatsCta", LoadPicture(Ruta_Acceso + "\tarjeta.bmp"))
    Toolbar2.ImageList = ImageList2
    Toolbar3.ImageList = ImageList3
    Toolbar4.ImageList = ImageList4
    Dim btnX As Button
    Dim btnY As Button
    Dim btnZ As Button
    Dim btnW As Button
    Toolbar1.Buttons.Add , , , tbrPlaceholder
    Toolbar2.Buttons.Add , , , tbrPlaceholder
    Toolbar3.Buttons.Add , , , tbrPlaceholder
    Toolbar4.Buttons.Add , , , tbrPlaceholder
    Set btnX = Toolbar1.Buttons.Add(, "Polizas", , tbrDefault, "Polizas")
    btnX.ToolTipText = "Polizas"
    Set btnX = Toolbar1.Buttons.Add(, "Cambiar", , tbrDefault, "Cambiar")
    btnX.ToolTipText = "Cambiar Subdirectorio"
    btnX.Description = btnX.ToolTipText
    Set btnX = Toolbar1.Buttons.Add(, "guardar", , tbrDefault, "guardar")
    btnX.ToolTipText = "Guardar aplicación."
    btnX.Description = btnX.ToolTipText
    Set btnY = Toolbar2.Buttons.Add(, "Imprimir", , tbrDefault, "Imprimir")
    btnY.ToolTipText = "Imprimir Cheque"
    btnY.Description = btnY.ToolTipText
    Set btnZ = Toolbar3.Buttons.Add(, "Borrcta", , tbrDefault, "Borrcta")
    btnZ.ToolTipText = "Borrar cuenta"
    btnZ.Description = btnZ.ToolTipText
    Set btnZ = Toolbar3.Buttons.Add(, "Borrscta", , tbrDefault, "Borrscta")
    btnZ.ToolTipText = "Borrar subcta."
    btnZ.Description = btnZ.ToolTipText
    Set btnZ = Toolbar3.Buttons.Add(, "Insecta", , tbrDefault, "Insecta")
    btnZ.ToolTipText = "Insertar subcta."
    Set btnW = Toolbar4.Buttons.Add(, "CatCta", , tbrDefault, "CatCta")
    btnW.ToolTipText = "Consultar Catalogo de Cuentas."
    Set btnW = Toolbar4.Buttons.Add(, "CatsCta", , tbrDefault, "CatsCta")
    btnW.ToolTipText = "Localizar Subcuentas."
    Label8.Visible = False
    Text7.Visible = False
    App.HelpFile = Ruta_Acceso + "\payuda2.hlp"
    inicio
    z1 = "##,###,##0.00"
    Mm(1) = "ENERO": Mm(2) = "FEBRERO": Mm(3) = "MARZO": Mm(4) = "ABRIL"
    Mm(5) = "MAYO": Mm(6) = "JUNIO": Mm(7) = "JULIO": Mm(8) = "AGOSTO"
    Mm(9) = "SEPTIEMBRE": Mm(10) = "OCTUBRE": Mm(11) = "NOVIEMBRE": Mm(12) = "DICIEMBRE"
    Mm(13) = "INCORPORACION":
    dd(1) = 31: dd(2) = 28: dd(3) = 31: dd(4) = 30
    dd(5) = 31: dd(6) = 30: dd(7) = 31: dd(8) = 31
    dd(9) = 30: dd(10) = 31: dd(11) = 30: dd(12) = 31
    dd(13) = 3
    CHECAP.Row = 0
    CHECAP.Col = 0: CHECAP.ColWidth(0) = 600: CHECAP.CellAlignment = 4: CHECAP.Text = "Cuenta"
    CHECAP.Col = 1: CHECAP.ColWidth(1) = 600:  CHECAP.CellAlignment = 4: CHECAP.Text = "SubCta"
    CHECAP.Col = 2: CHECAP.ColWidth(2) = 3350:  CHECAP.CellAlignment = 4: CHECAP.Text = "Nombre"
    CHECAP.Col = 3: CHECAP.ColWidth(3) = 1200:  CHECAP.CellAlignment = 4: CHECAP.Text = "Parcial"
    CHECAP.Col = 4: CHECAP.ColWidth(4) = 1100:  CHECAP.CellAlignment = 4: CHECAP.Text = "Debe"
    CHECAP.Col = 5: CHECAP.ColWidth(5) = 1100:  CHECAP.CellAlignment = 4: CHECAP.Text = "Haber"
    CHECAP.Col = 6: CHECAP.ColWidth(6) = 80
    CHECAP.Col = 7: CHECAP.ColWidth(7) = 80
    CHECAP.Col = 8: CHECAP.ColWidth(8) = 80
    CHECAP.Col = 9: CHECAP.ColWidth(9) = 80
    CHECAP.Row = 1:
    Rem Open Ruta_Acceso_Contr + "\CATMAY" For Random As 2 Len = Len(CATMAY)
    Rem cm = LOF(2) / Len(CATMAY)
    sigpaso
End Sub


Private Sub Form_Resize()
  CHECAP.Width = ScaleWidth * 0.92
  CHECAP.Height = ScaleHeight * 0.4
End Sub

Private Sub Form_Terminate()
    ArchSal_Click 0
End Sub

Private Sub Form_Unload(Cancel As Integer)
   If ultimo.renglon > 1 And ultimo.poliza = 0 Then
      mensaje = "Va a salir sin archivar la poliza "
      respuesta = MsgBox(mensaje, vbYesNo + vbCritical + vbDefaultButton2, "Captura de datos")
      If respuesta = vbYes Then
          Close
          End
      End If
      Else
        Close
        End
        Unload CHEQUES
        
   End If
End Sub




Private Sub ImpAjte_Click()
    Load AJTECH
    AJTECH.Show 1
End Sub

Private Sub impche_Click()
 If ultimo.TipoCap = 0 Then
   If ultimo.renglon <= 1 Then
       MsgBox "No existe cheque", vbCritical, "Captura de cheques"
       Else
        verificar suma_de, suma_ha, Ok_che
        If Ok_che = 1 Then
            CommonDialog1.CancelError = True
            On Error GoTo errimprli
            CommonDialog1.Flags = cdlPDPrintSetup
            CommonDialog1.ShowPrinter
            Printer.Orientation = CommonDialog1.Orientation
            anterior = Printer.Font
            medidant = Printer.FontSize
            Printer.Font = "Arial"
            Printer.FontSize = 10
            lin_che 1, 1
        End If
   End If
   Else
   Rem aqui va la redaccion para imprimir la póliza
End If
errimprli:

End Sub

Private Sub MeAbr_Click(Index As Integer)
    Label2.Caption = "de " + RTrim(Mm(4)) + " de  " + Datos.a_o
    m_m = Index
    Label2.BackColor = &H8000000F
    localizarpoliza
    Text3.SetFocus
End Sub

Private Sub MeAgo_Click(Index As Integer)
   Label2.Caption = "de " + RTrim(Mm(8)) + " de " + Datos.a_o
   m_m = Index
   Label2.BackColor = &H8000000F
   localizarpoliza
   Text3.SetFocus
End Sub

Private Sub MeDic_Click(Index As Integer)
    Label2.Caption = "de " + RTrim(Mm(12)) + " de  " + Datos.a_o
    m_m = Index
    Label2.BackColor = &H8000000F
    localizarpoliza
    Text3.SetFocus
End Sub

Private Sub MeEne_Click(Index As Integer)
     Label2.Caption = "de " + RTrim(Mm(1)) + " de  " + Datos.a_o
     m_m = Index
     Label2.BackColor = &H8000000F
     localizarpoliza
     Text3.SetFocus
End Sub

Private Sub MeFeb_Click(Index As Integer)
     Label2.Caption = "de " + RTrim(Mm(2)) + " de  " + Datos.a_o
     m_m = Index
     Label2.BackColor = &H8000000F
     localizarpoliza
     Text3.SetFocus
End Sub

Private Sub MeJul_Click(Index As Integer)
     Label2.Caption = "de " + RTrim(Mm(7)) + " de  " + Datos.a_o
     m_m = Index
     Label2.BackColor = &H8000000F
     localizarpoliza
     Text3.SetFocus
End Sub

Private Sub MeJun_Click(Index As Integer)
     Label2.Caption = "de " + RTrim(Mm(6)) + " de  " + Datos.a_o
     m_m = Index
     Label2.BackColor = &H8000000F
     localizarpoliza
     Text3.SetFocus
End Sub

Private Sub MeMar_Click(Index As Integer)
    Label2.Caption = "de " + RTrim(Mm(3)) + " de  " + Datos.a_o
    m_m = Index
    Label2.BackColor = &H8000000F
    localizarpoliza
    Text3.SetFocus
End Sub

Private Sub MeMay_Click(Index As Integer)
    Label2.Caption = "de " + RTrim(Mm(5)) + " de  " + Datos.a_o
    m_m = Index
    Label2.BackColor = &H8000000F
    localizarpoliza
    Text3.SetFocus
End Sub

Private Sub MeNov_Click(Index As Integer)
    Label2.Caption = "de " + RTrim(Mm(11)) + " de  " + Datos.a_o
    m_m = Index
    Label2.BackColor = &H8000000F
    localizarpoliza
    Text3.SetFocus
End Sub

Private Sub MeOct_Click(Index As Integer)
    Label2.Caption = "de " + RTrim(Mm(10)) + " de  " + Datos.a_o
    m_m = Index
    Label2.BackColor = &H8000000F
    localizarpoliza
    Text3.SetFocus
End Sub

Private Sub MeSep_Click(Index As Integer)
     Label2.Caption = "de " + RTrim(Mm(9)) + " de  " + Datos.a_o
     m_m = Index
     Label2.BackColor = &H8000000F
     localizarpoliza
     Text3.SetFocus
End Sub


Private Sub mesinc_Click()
    Label2.Caption = RTrim(Mm(13)) + " de saldos " + (Datos.a_o)
     m_m = 13
     Label2.BackColor = &H8000000F
     localizarpoliza
     Rem Text3.Text = "Asiento de "
     Text3.SetFocus
     
End Sub

Private Sub Text1_KeyPress(KeyAscii As Integer)
     If KeyAscii = 13 Then
        If Val(Text3.Text) < 1 Then Text3.Text = 1
        Text1.Text = UCase(Text1.Text)
        Text2.SetFocus
        Exit Sub
     End If
End Sub

Private Sub Text2_KeyPress(KeyAscii As Integer)
    If KeyAscii = 13 Then
        gt_bi# = Text2.Text
        Text2.Text = Format(gt_bi#, z1)
        Aletra gt_bi#
        Label7.Caption = String(5, "*") + LetrVal + String(5, "*")
        Text4.SetFocus
        Exit Sub
    End If
    
    If KeyAscii < 48 Or KeyAscii > 57 Then
        Text3.Text = ""
    End If

End Sub

Private Sub Text3_KeyPress(KeyAscii As Integer)
    On Error GoTo VETE
    If KeyAscii = 13 Then
        If (Text3.Text > dd(m_m)) Then
            Text3.Text = ""
            MsgBox "Dia no valido intente de nuevo"
            Exit Sub
        Else
            dia = Text3.Text
            Text3.Text = Format(dia, "###0")
            If ultimo.TipoCap = 0 Then
                Text1.SetFocus
            Else
                Text7.SetFocus
            End If
            Exit Sub
        End If
    End If
    
    valida = 0
    depura KeyAscii, valida
    
    If valida = 1 Then
        rapidin
        Text3.Text = ""
    End If

Exit Sub

VETE:

    MsgBox (Err.Description)
End Sub
Private Sub CHECAP_EnterCell()
   If CHECAP.Row > ultimo.renglon + 1 Then CHECAP.Row = ultimo.renglon + 1
   valcelant = CHECAP.Text
   If CHECAP.Row > 0 Then
            CHECAP.CellBackColor = vbGreen
            
   End If
   
End Sub



Private Sub Text4_KeyPress(KeyAscii As Integer)
     If KeyAscii = 13 Then
        Text4.Text = UCase(Text4.Text)
        Text5.SetFocus
     End If

End Sub


Private Sub Text5_KeyPress(KeyAscii As Integer)
   If KeyAscii = 13 Then
        
        Text5.Text = Text5.Text
        CHECAP.Row = 1: CHECAP.Col = 0
        CHECAP_LeaveCell
        CHECAP_EnterCell
        CHECAP.SetFocus
   End If

End Sub

Private Sub Text6_Change()
     CHECAP.Text = Text6.Text
End Sub
Private Sub TEXT6_GotFocus()
 On Error Resume Next
    SendKeys "{end}"
End Sub
Private Sub TEXT6_KeyPress(KeyAscii As Integer)
 On Error GoTo SAFT
        Select Case KeyAscii
       Case 13
           Text6.Text = UCase(Text6.Text)
           If Text6.Text <> "" Then
        Select Case CHECAP.Col
           Case 10
              CHECAP.Text = Text6.Text
              ultimo.redaccion = CHECAP.Text
           Case 0
             If (Text7.Text = "") And (ultimo.TipoCap = 1) Then
                    MsgBox "No existe redacción para este asiento"
                    Text7.Text = "Sin redaccion"
                    Text7.SetFocus
                Exit Sub
            End If
 
             If CHECAP.Row = 1 Then verct_a = 1 Else verct_a = 0
             If CHECAP.TextMatrix(CHECAP.Row - 1, 8) <> "" Then
                 verct_a = CHECAP.TextMatrix(CHECAP.Row - 1, 8)
             End If
             
                If (trcta.inicia > 0) And (verct_a > 0) Then
                        MsgBox "La anterior es una cuenta "
                        CHECAP.TextMatrix(CHECAP.Row, 0) = ""
                        CHECAP.Col = 1
                        Exit Sub
                End If
            CHECAP.Text = Text6.Text
            
            Close 2: Open "CATMAY" For Random As #2 Len = Len(CATMAY)
            cm = LOF(2) / Len(CATMAY)
            NoEncontrada = 0
            For r = 1 To cm: Get 2, r, CATMAY
                
                If Val(CATMAY.B1) = CHECAP.Text Then
                  
                  trcta.num = CATMAY.B1
                  trcta.nombre = CATMAY.B2
                  trcta.donde = r
                  trcta.inicia = Val(CATMAY.B4)
                  trcta.termina = Val(CATMAY.B5)
                  NoEncontrada = 1
                  ultimo.renglon = ultimo.renglon + 1
                  If (Alarma.Cos = 1) And (Check2.Value = 1) Then
                     If Dir_Costos <= "" Then
                           MsgBox "No existe directorio de costos", vbExclamation
                           Else
                           If ultimo.TipoCap = 0 Then
                                Alarma.Rda = LTrim(RTrim(Text5.Text)) + " " + Left(Text1.Text, 20) + " " + Left(Text4.Text, 8)
                                Else
                                Alarma.Rda = RTrim(Text7.Text)
                           End If
                           Alarma.Cos = 0
                           CapCst.Show 1
                      End If
                  End If
                  
                  If (CHECAP.Text = 4001) And (Check2.Value = 1) Then
                     Alarma.Cos = 1
                  End If
                  mostrar_cta
                  Exit For
                  
                End If
            Next r
            
            Close 2
            If NoEncontrada = 0 Then
                MsgBox "No existe la cuenta solicitada intente de nuevo", vbCritical, "Captura de datos"
                CHECAP.Text = ""
                Text6.Text = ""
                CHECAP_LeaveCell
                CHECAP_EnterCell
                                    
            End If
            
           Case 1
             
            recupera
            
           If trcta.inicia <= 0 Then
                  MsgBox "Verifique La cuenta "
                  CHECAP.TextMatrix(CHECAP.Row, 1) = ""
                  CHECAP.Col = 1
            
           End If
           If CHECAP.TextMatrix(CHECAP.Row, 0) <> "" Then
                 'nada porque se trata de una cuenta
             Else
             If CHECAP.TextMatrix(CHECAP.Row, 3) <> "" Then
                    
                    valcelant = CHECAP.TextMatrix(CHECAP.Row, 3)
                    Rem REMENDANDO
                    c_ambiar = 1: impor_te = 0
                    cam_saldo
                    CHECAP.TextMatrix(CHECAP.Row, 3) = ""
             End If
             Close 3: Open "CATAUX" For Random As #3 Len = Len(CATAUX)
             Dm = LOF(3) / Len(CATAUX)
            
            For r = trcta.inicia To trcta.termina: Get 3, r, CATAUX
                califica = Val(CATAUX.C1)
                If califica = 0 Then
                    ultimo.ubi = r
                    Exit For
                    Else
                    ultimo.num = Val(CATAUX.C1)
                    ultimo.ubi = r:

                End If
            Next r
            
            For r = trcta.inicia To trcta.termina: Get 3, r, CATAUX
                If Val(CATAUX.C1) = CHECAP.Text Then
                  Rem califica = Val(CATAUX.C1)
                  trscta.num = CATAUX.C1
                  trscta.nombre = CATAUX.C2
                  trscta.donde = r
                  mostrar_scta
                  ultimo.num = 0
                  Close 3
                  Exit Sub
                  
                End If
            Next r
            If ultimo.ubi = 0 Then
                MsgBox "Ya no existe espacio para este auxiliar ", vbCritical + vbDefaultButton1
                Exit Sub
            End If
            If (ultimo.num > 0) Or (califica = 0) Then
                    
                    mensaje = "El último número usado es " + Str(ultimo.num) + " el próximo seria " + Str(ultimo.num + 1) & (Chr(13) + Chr$(10)) + "Desea usar el " + Text6.Text
                    
                    If CHECAP.Text <> (ultimo.num + 1) Then
                        respuesta = MsgBox(mensaje, vbYesNoCancel + vbCritical + vbDefaultButton2, "Captura de datos")
                        If respuesta = vbCancel Then
                            Exit Sub
                        End If
                        If respuesta = vbYes Then
                           trscta.donde = 0
                           CHECAP.Text = Text6.Text
                           trscta.num = CHECAP.Text
                           CHECAP.Col = CHECAP.Col + 1
                           CHECAP_LeaveCell
                           CHECAP_EnterCell
                           Else
                           
                           Text6.Text = ultimo.num + 1
                           CHECAP.Text = Text6.Text
                           trscta.num = CHECAP.Text
                           CHECAP_LeaveCell
                           CHECAP_EnterCell
                        End If
                        Else
                        
                           CHECAP.Col = CHECAP.Col + 1
                           
                           Text6.Text = ""
                           CHECAP.Text = ""
                           trscta.donde = 0
                           CHECAP_LeaveCell
                           CHECAP_EnterCell

                    End If
                End If
                
            End If
            Case 2
                 
               Rem On Error GoTo saltin
              If CHECAP.TextMatrix(CHECAP.Row, 1) = "" Then
                        MsgBox "No existe numero de subcuenta"
                        Text6.Text = ""
                        CHECAP.Col = 1
              Else
                        If trscta.donde > 0 Then
                            
                            Close 3
                            Open "CATAUX" For Random As 3 Len = Len(CATAUX)
                            Rem Get 3, trscta.donde, CATAUX
                            Get 3, trscta.donde, CATAUX
                            CATAUX.C1 = CHECAP.TextMatrix(CHECAP.Row, 1)
                            CATAUX.C2 = LTrim(UCase(Text6.Text))
                            Put 3, trscta.donde, CATAUX
                             CHECAP.Text = LTrim(UCase(Text6.Text))
                            Get 3, trscta.donde, CATAUX
                            trscta.refer = CHECAP.TextMatrix(CHECAP.Row, 7)
                            trscta.num = CATAUX.C1
                            trscta.nombre = LTrim(UCase(Text6.Text))
                            mostrar_scta
                            ultimo.num = 0

                        Else
                            
                            CATAUX.C1 = CHECAP.TextMatrix(CHECAP.Row, 1)
                            CATAUX.C2 = UCase(LTrim(RTrim(Text6.Text)))
                            Put 3, ultimo.ubi, CATAUX
                            
                            Select Case trcta.num
                            Rem trcta.num = CATMAY.B1
                            Case 1103
                                Put 3, (ultimo.ubi + 400), CATAUX
                                Put 3, (ultimo.ubi + 800), CATAUX
                            Case 1104
                                Put 3, (ultimo.ubi - 400), CATAUX
                                Put 3, (ultimo.ubi + 400), CATAUX
                            Case 1105
                                Put 3, (ultimo.ubi - 400), CATAUX
                                Put 3, (ultimo.ubi - 800), CATAUX
                            Case Else
                                Rem  NADA
                            End Select
                            
                            CHECAP.Text = LTrim(UCase(Text6.Text))
                            Get 3, ultimo.ubi, CATAUX
                            trscta.num = CATAUX.C1
                            trscta.nombre = UCase(Text6.Text)
                            trscta.donde = ultimo.ubi
                            mostrar_scta
                            ultimo.num = 0

                        End If
                        Close 3
                        CHECAP_LeaveCell
                        CHECAP_EnterCell
              End If
saltin:
               Rem termina case 2
            Case 3
            If Text6.Text <> "" Then
                    impor_te = Text6.Text
                    CHECAP.CellAlignment = 7
                    ultimo.renglon = ultimo.renglon + 1
                    CHECAP.TextMatrix(CHECAP.Row, CHECAP.Col) = Format(impor_te, z1)
                    cam_saldo
                    CHECAP.Row = CHECAP.Row + 1: CHECAP.Col = 1
                    CHECAP_LeaveCell
                    CHECAP_EnterCell
                
            End If
        Case 4
           verifica_edicion
           If No_SeModifica = 0 Then
                ultimo.renglon = ultimo.renglon + 1
                impor_te = Text6.Text
                CHECAP.TextMatrix(CHECAP.Row, 4) = Format(impor_te, z1)
                VerSumas
                CHECAP.Row = CHECAP.Row + 1: CHECAP.Col = 0
                CHECAP_LeaveCell
                CHECAP_EnterCell
                Else
                Text6.Text = valcelant
                impor_te = Text6.Text
                CHECAP.TextMatrix(CHECAP.Row, 4) = Format(impor_te, z1)
                VerSumas
                CHECAP.Row = CHECAP.Row + 1: CHECAP.Col = 1
                CHECAP_LeaveCell
                CHECAP_EnterCell

                                
           End If
         Case 5
           verifica_edicion
           If No_SeModifica = 0 Then
                ultimo.renglon = ultimo.renglon + 1
                impor_te = Text6.Text
                CHECAP.TextMatrix(CHECAP.Row, 5) = Format(impor_te, z1)
                VerSumas
                CHECAP.Row = CHECAP.Row + 1: CHECAP.Col = 0
                CHECAP_LeaveCell
                CHECAP_EnterCell
                Else
                Text6.Text = valcelant
                impor_te = Text6.Text
                CHECAP.TextMatrix(CHECAP.Row, 5) = Format(impor_te, z1)
                VerSumas
                CHECAP.Row = CHECAP.Row + 1: CHECAP.Col = 1
                CHECAP_LeaveCell
                CHECAP_EnterCell
            End If
           
           
       End Select
        End If
       Case 27
         
        Text6.Text = valcelant
        CHECAP.SetFocus
       Rem nada
       Case Else
        
        CHECAP.Text = Text6.Text
        valida = 0
        If CHECAP.Col = 2 Then
           'NADA
           Else
            valida = 0
            If CHECAP.Col < 10 Then depura KeyAscii, valida
            If valida = 1 Then
                rapidin
                Text6.Text = ""
            End If
        End If
    End Select
SAFT:
End Sub

Private Sub CHECAP_LeaveCell()
 If CHECAP.Row > 0 Then
    CHECAP.CellBackColor = vbWhite
    
 End If
End Sub

Private Sub CHECAP_RowColChange()
     
     If (CHECAP.TextMatrix(CHECAP.Row, 9) = "B") Then
           trscta.refer = CHECAP.Row
           trcta.inicia = CHECAP.TextMatrix(CHECAP.Row, 7)
           trcta.termina = CHECAP.TextMatrix(CHECAP.Row, 8)
           
     End If
     If (CHECAP.TextMatrix(CHECAP.Row, 9) = "C") Then
            c_ambiar = 0
       If (CHECAP.TextMatrix(CHECAP.Row, 7) <> "") Then
            c_ambiar = 0
            trscta.refer = CHECAP.TextMatrix(CHECAP.Row, 7)
            trcta.inicia = CHECAP.TextMatrix(trscta.refer, 7)
            trcta.termina = CHECAP.TextMatrix(trscta.refer, 8)
            If (CHECAP.TextMatrix(CHECAP.Row, 3) <> "") Then c_ambiar = 1
            Else
            c_ambiar = 0
       End If
     End If
    
     If CHECAP.Text <> "" Then valcelant = CHECAP.Text
     Text6.Text = CHECAP.Text
     
End Sub
Private Sub CHECAP_KeyDown(KeyCode As Integer, Shift As Integer)
      Select Case KeyCode
            Case vbKeyDelete
                CHECAP.Text = ""
                Text6.Text = CHECAP.Text
            Case vbKeyF2
                If CHECAP.Text <> "" Then valcelant = CHECAP.Text
                Text6.Text = LTrim(RTrim(CHECAP.Text))
                Text6.SetFocus
               
       End Select
End Sub

Private Sub CHECAP_KeyPress(KeyAscii As Integer)
         valcelant = CHECAP.Text
         Text6.Text = Chr$(KeyAscii)
       Text6.SetFocus
End Sub

Private Sub Text6_LostFocus()
     TEXT6_KeyPress 13
End Sub

Private Sub Text7_KeyPress(KeyAscii As Integer)
   If KeyAscii = 13 Then
        Text7.Text = UCase(Text7.Text)
        ultimo.redaccion = Text7.Text
        If Val(Text3.Text) < 1 Then Text3.Text = 1
        If CHECAP.Row < 1 Then CHECAP.Row = 1
        If CHECAP.Col <> 1 Then CHECAP.Col = 0
        
        CHECAP_LeaveCell
        CHECAP_EnterCell
        CHECAP.SetFocus
   End If
End Sub

Private Sub Toolbar1_ButtonClick(ByVal Button As MSComctlLib.Button)
     Select Case Button.Key
       Case Is = "Polizas"
            Verpol_Click
       Case Is = "Cambiar"
            ArchCam_Click
       Case Is = "guardar"
            ArcGuar_Click
     End Select

End Sub

Private Sub toolbar2_ButtonClick(ByVal Button As Button)
     Select Case Button.Key
       Case Is = "Imprimir"
            impche_Click
     End Select
End Sub

Private Sub toolbar3_ButtonClick(ByVal Button As Button)
       Select Case Button.Key
              Case Is = "Borrcta"
                   editCta_Click
              Case Is = "Borrscta"
                   EdiEliScta_Click
              Case Is = "Insecta"
                   EdiAgrScta_Click
                   
       End Select
       
End Sub

Private Sub toolbar4_ButtonClick(ByVal Button As Button)
      Select Case Button.Key
             Case Is = "CatCta"
                  verctas_Click 1
             Case Is = "CatsCta"
                  VerSctas_Click 2
      End Select
      
End Sub





Private Sub VerAxMay_Click()
   MayorAuxiliar.Show 1
End Sub

Private Sub verctas_Click(Index As Integer)
    VerAnte = CHECAP.Row - 1
    If VerAnte <= 0 Then VerAnte = 1: ultimo.renglon = 1
        
    If (CHECAP.TextMatrix(VerAnte, 0) <> "") And (trcta.inicia > 0) Then
        
        MsgBox "La anterior es una cuenta "
        CHECAP.Col = 1
        
         Else
        
        Close #1
        Rem Load CatalCta
        ultimo.ubi = 0
        CatalCta.Show 1
        If ultimo.ubi = 1 Then
            mostrar_cta
        End If
     End If
   Clipboard.Clear
End Sub
Sub mostrar_scta()
  CHECAP.TextMatrix(CHECAP.Row, 0) = ""
  CHECAP.TextMatrix(CHECAP.Row, 1) = trscta.num
  CHECAP.TextMatrix(CHECAP.Row, 2) = " " + trscta.nombre
  Rem CHECAP.TextMatrix(CHECAP.Row, 3) = ""
  CHECAP.TextMatrix(CHECAP.Row, 4) = ""
  CHECAP.TextMatrix(CHECAP.Row, 5) = ""
  CHECAP.TextMatrix(CHECAP.Row, 6) = trscta.donde
  CHECAP.TextMatrix(CHECAP.Row, 7) = trscta.refer
  CHECAP.TextMatrix(CHECAP.Row, 9) = "C"
  If ultimo.TipoCap = 1 Then CHECAP.TextMatrix(CHECAP.Row, 10) = ultimo.redaccion
  CHECAP.Col = 3
  CHECAP_LeaveCell
  CHECAP_EnterCell

End Sub
Sub mostrar_cta()
   If trcta.num > 0 Then
            If CHECAP.Row < 1 Then CHECAP.Row = 1
            CHECAP.TextMatrix(CHECAP.Row, 0) = trcta.num
            CHECAP.TextMatrix(CHECAP.Row, 1) = ""
            CHECAP.TextMatrix(CHECAP.Row, 2) = " " + trcta.nombre
            CHECAP.TextMatrix(CHECAP.Row, 6) = trcta.donde
            CHECAP.TextMatrix(CHECAP.Row, 7) = trcta.inicia
            CHECAP.TextMatrix(CHECAP.Row, 8) = trcta.termina
            CHECAP.TextMatrix(CHECAP.Row, 9) = "B"
            trscta.refer = CHECAP.Row
            If trcta.inicia > 0 Then
                If ultimo.TipoCap = 1 Then CHECAP.TextMatrix(CHECAP.Row, 10) = Text7.Text
                CHECAP.TextMatrix(CHECAP.Row + 1, 7) = CHECAP.Row
                CHECAP.TextMatrix(CHECAP.Row + 1, 9) = "C"
                CHECAP.Row = CHECAP.Row + 1: CHECAP.Col = 1
                CHECAP_LeaveCell
                CHECAP_EnterCell
                Else
                CHECAP.Row = CHECAP.Row: CHECAP.Col = 4
                CHECAP_LeaveCell
                CHECAP_EnterCell
            End If
            
  End If

End Sub
Sub DatosAnteriores()
     
     antes1.inicia = trcta.inicia
     antes1.finaliza = trcta.termina
     
End Sub
Sub DatosActuales()
     
     trcta.inicia = antes1.inicia
     trcta.termina = antes1.finaliza
End Sub

Private Sub VerEst_Click()
   
   Balance.Show
   Clipboard.Clear
End Sub

Private Sub Verpol_Click()
    Rem ReturnValue = Shell("C:\Archivos de programa\captura\polizas.exe", 1)      ' Ejecuta la Calculadora.
    Rem AppActivate ReturnValue       ' Activa la Calculadora.
    
    CONS_ULTA = 1
    Close
    Poliza1.Show
    
End Sub

Private Sub VerSctas_Click(Index As Integer)
    Close #1
    If trcta.inicia <= 0 Then
          MsgBox "Verifique La cuenta "
          Else
          ultimo.ubi = 0
          Close 3: Open "CATAUX" For Random As 3 Len = Len(CATAUX)
          Dm = LOF(3) / Len(CATAUX)
          Load CATSUB
          CATSUB.Show 1
    End If
    If ultimo.ubi > 0 Then mostrar_scta
    Clipboard.Clear
End Sub
Sub lin_che(empieza, termina)
   antes = Printer.FontSize
   anntes$ = Printer.FontName
   
   anchopapel = Printer.Height
   largopapel = Printer.Width
   
    Printer.Height = 10064
    Printer.Width = 12232
    
   
   Printer.Font = "MS Sans Serif"
   Printer.FontSize = 8
   
    Close 8
    Open "cheque.ajt" For Random As 8 Len = Len(formajte)
    cmaj = LOF(8) / Len(formajte)
 If cmaj = 0 Then
    respuesta = MsgBox("No existen tabuladores para imprimir cheque.", vbCritical, "Impresion Cheques")
    Else
    Get 8, 1, formajte
    numche = Text5.Text
    If numche = "" Then numche = 0
    If numche = 0 Then
        
        numche = InputBox("Dame el numero de cheque", "Captura de Cheques")
        If numche = "" Then numche = 0
        If numche <= 0 Then r = termina: GoTo saltoimpre
    End If
    If Text3.Text = "" Then
       MsgBox "No existe fecha ", vbCritical, "Captura de cheques"
       Exit Sub
    End If
   For r = empieza To termina
      nombrecillo = Text1.Text
      If nombrecillo = "" Then
            MsgBox "No existe beneficiario ", vbCritical, "Captura de cheques"
            r = termina: GoTo saltoimpre
      End If
      For ppe = 1 To formajte.totr
       Select Case (ppe)
            Case formajte.fechar
                Printer.Print Tab(formajte.fechac);
                Printer.Print RTrim(Text3.Text) + " " + RTrim(Label2.Caption)
            Case formajte.benefr
                Printer.Print Tab(formajte.benefc);
                Printer.Print nombrecillo;
                OPERACION = Text2.Text
                If formajte.benefr = formajte.impnumr Then
                   Printer.Print Tab(formajte.impnumc); Format(OPERACION, z1)
                End If
            Case formajte.impnumr
                Printer.Print Tab(formajte.impnumc); Format(OPERACION, z1)
            Case formajte.impletr
                Printer.Print Tab(formajte.impletc);
                Printer.Print Label7.Caption;

            Case formajte.concepr
                Printer.Print Tab(formajte.concepc);
                Printer.Print Text4.Text; "              ";
                If Check1.Value = 1 Then
                   Printer.Print RTrim(Datos.D1); " # "; numche
                End If
            Case formajte.inicopr
            If (ultimo.renglon > 11) Then
                    Printer.Print Tab(formajte.Name);
                    Printer.Print "ver Aplicación anexa. "
                    
                Else
                
                For i = 1 To ultimo.renglon: Rem CHECAP.Rows - 1
                 If CHECAP.TextMatrix(i, 0) <> "" Then
                    Printer.Print Tab(formajte.CTA);
                    colocar ancho2, CHECAP.TextMatrix(i, 0), "####0"
                    Printer.CurrentX = Printer.CurrentX + ancho2
                    Printer.Print Format(CHECAP.TextMatrix(i, 0), "####0");
                    Else
                    Printer.Print Tab(formajte.scta);
                    colocar ancho2, CHECAP.TextMatrix(i, 1), "####0"
                    Printer.CurrentX = Printer.CurrentX + ancho2
                    Printer.Print Format(CHECAP.TextMatrix(i, 1), "####0");
                 End If
                 Printer.Print Tab(formajte.Name); CHECAP.TextMatrix(i, 2);
                 If CHECAP.TextMatrix(i, 3) <> "" Then
                     Printer.Print Tab(formajte.parcialc);
                     colocar ancho2, CHECAP.TextMatrix(i, 3), "#,##0.00"
                     Printer.CurrentX = Printer.CurrentX + ancho2
                     Printer.Print Format(CHECAP.TextMatrix(i, 3), z1)
                 End If
                 If CHECAP.TextMatrix(i, 4) <> "" Then
                     Printer.Print Tab(formajte.debec);
                     colocar ancho2, CHECAP.TextMatrix(i, 4), z1
                     Printer.CurrentX = Printer.CurrentX + ancho2
                     Printer.Print Format(CHECAP.TextMatrix(i, 4), z1)
                 End If
                 If CHECAP.TextMatrix(i, 5) <> "" Then
                     Printer.Print Tab(formajte.haberc);
                     colocar ancho2, CHECAP.TextMatrix(i, 5), z1
                     Printer.CurrentX = Printer.CurrentX + ancho2
                     Printer.Print Format(CHECAP.TextMatrix(i, 5), z1)
                 End If
                
               Next i
            End If
            Case formajte.sumasr
            If (ultimo.renglon < 12) Then
                
                Printer.Print Tab(formajte.debec);
                colocar ancho2, CHECAP.TextMatrix((ultimo.renglon + 1), 4), z1
                Printer.CurrentX = Printer.CurrentX + ancho2
                Printer.Print Format(CHECAP.TextMatrix((ultimo.renglon + 1), 4), z1);
                Printer.Print Tab(formajte.haberc);
                colocar ancho2, CHECAP.TextMatrix((ultimo.renglon + 1), 5), z1
                Printer.CurrentX = Printer.CurrentX + ancho2
                Printer.Print Format(CHECAP.TextMatrix((ultimo.renglon + 1), 5), z1)
            End If
       End Select
        Printer.Print
   Next ppe
   
   If r < termina Then
            Printer.NewPage
         If pausa = 1 Then
                 respuesta = MsgBox("Acomode papel antes de continuar", vbOKCancel + vbCritical + vbDefaultButton2, "Impresion cheques")
            If respuesta = vbOK Then
                    Rem nada
                Else
                    r = termina
                    GoTo saltoimpre
        
             End If
          End If
     End If
Next r
 
saltoimpre:
   ultimo.Impresion = 1
   Close 8, 2
   Printer.EndDoc
   Printer.Height = anchopapel
   Printer.Width = largopapel
   Printer.FontSize = antes
   Printer.FontName = anntes$
   Printer.FontBold = False
End If
End Sub


Private Sub VerSum_Click()
   verificar 0, 0, 1
End Sub
Sub DivY()
   Rem ********** rutinas chicas
   Rem ********** columna 0
   Rem ********** columna 1
   
End Sub
