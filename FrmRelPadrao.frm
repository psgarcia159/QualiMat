VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{FAEEE763-117E-101B-8933-08002B2F4F5A}#1.1#0"; "DBLIST32.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form FrmRelBalcao 
   ClientHeight    =   2745
   ClientLeft      =   2745
   ClientTop       =   2970
   ClientWidth     =   5430
   Icon            =   "FrmRelPadrao.frx":0000
   LinkTopic       =   "Form1"
   ScaleHeight     =   2745
   ScaleWidth      =   5430
   Begin VB.Frame FraClientesClass 
      Caption         =   "Escopo:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   1005
      Left            =   225
      TabIndex        =   8
      Top             =   960
      Width           =   5070
      Begin VB.Data DatStatus 
         Caption         =   "DatStatus"
         Connect         =   "Access"
         DatabaseName    =   ""
         DefaultCursorType=   0  'DefaultCursor
         DefaultType     =   2  'UseODBC
         Exclusive       =   0   'False
         Height          =   345
         Left            =   2070
         Options         =   0
         ReadOnly        =   0   'False
         RecordsetType   =   1  'Dynaset
         RecordSource    =   ""
         Top             =   405
         Visible         =   0   'False
         Width           =   2010
      End
      Begin MSDBCtls.DBCombo CboStatus 
         Bindings        =   "FrmRelPadrao.frx":0442
         Height          =   315
         Left            =   1305
         TabIndex        =   2
         Top             =   420
         Width           =   3660
         _ExtentX        =   6456
         _ExtentY        =   556
         _Version        =   393216
         ListField       =   "stat_tx_status"
         BoundColumn     =   "stat_cd_status"
         Text            =   ""
      End
      Begin VB.Label LblStatus 
         Alignment       =   2  'Center
         Caption         =   "Classificação:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   90
         TabIndex        =   9
         Top             =   465
         Width           =   1200
      End
   End
   Begin VB.Frame FraAniversarios 
      Caption         =   "Período:"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   765
      Left            =   225
      TabIndex        =   5
      Top             =   105
      Width           =   5055
      Begin MSMask.MaskEdBox MskInicio 
         Height          =   315
         Left            =   1815
         TabIndex        =   0
         Top             =   300
         Width           =   615
         _ExtentX        =   1085
         _ExtentY        =   556
         _Version        =   393216
         MaxLength       =   5
         Mask            =   "##/##"
         PromptChar      =   " "
      End
      Begin MSMask.MaskEdBox MskFim 
         Height          =   315
         Left            =   3345
         TabIndex        =   1
         Top             =   300
         Width           =   615
         _ExtentX        =   1085
         _ExtentY        =   556
         _Version        =   393216
         MaxLength       =   5
         Mask            =   "##/##"
         PromptChar      =   " "
      End
      Begin VB.Label Label4 
         Alignment       =   2  'Center
         Caption         =   "Início:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   1080
         TabIndex        =   7
         Top             =   330
         Width           =   735
      End
      Begin VB.Label Label2 
         Alignment       =   2  'Center
         Caption         =   "Fim:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   255
         Left            =   2925
         TabIndex        =   6
         Top             =   330
         Width           =   375
      End
   End
   Begin Threed.SSCommand CmdImprimir 
      Height          =   375
      Left            =   3360
      TabIndex        =   3
      Top             =   2265
      Width           =   975
      _Version        =   65536
      _ExtentX        =   1720
      _ExtentY        =   661
      _StockProps     =   78
      Caption         =   "&Imprimir"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
   Begin Threed.SSCommand CmdCancelar 
      Height          =   375
      Left            =   4425
      TabIndex        =   4
      Top             =   2265
      Width           =   975
      _Version        =   65536
      _ExtentX        =   1720
      _ExtentY        =   661
      _StockProps     =   78
      Caption         =   "&Cancelar"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
   End
End
Attribute VB_Name = "FrmRelBalcao"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Private Sub CmdCancelar_Click()
    Unload Me
End Sub
Private Sub CmdImprimir_Click()

    Dim FiltroStatus As String, FiltroCliente As String, FiltroPeriodo As String
    Dim TemCondicao As Boolean
    Dim Ano, Mes, Dia As Integer
    
'************************************************************************************************
'Comum a todas as impressões
    FrmRelBalcao.MousePointer = vbHourglass
'************************************************************************************************
    If XOrigem = "RelClientesAniver" Then
        MdiPrincipal.Report1.WindowTitle = "Relação de Aniversariantes"
        MdiPrincipal.Report1.ReportFileName = PRaiz + "\RelClientesAniver.rpt"
    ElseIf XOrigem = "RelClientesClass" Then
        MdiPrincipal.Report1.WindowTitle = "Relação de Clientes por Classificação"
        MdiPrincipal.Report1.ReportFileName = PRaiz + "\RelClientesClass.rpt"
    ElseIf XOrigem = "RelClientesOA" Then
        MdiPrincipal.Report1.WindowTitle = "Relação de Clientes por Ordem Alfabética"
        MdiPrincipal.Report1.ReportFileName = PRaiz + "\RelClientesOA.rpt"
    End If
        
    Ano = Year(Now)
    'Período
    If XOrigem = "RelClientesAniver" Then
        If IsDate(MskInicio.Text) And IsDate(MskFim.Text) Then
            MdiPrincipal.Report1.SelectionFormula = "Date(" & Ano & ",Month({Clientes.clie_dt_nascimento}),Day({Clientes.clie_dt_nascimento})) <= Date(" + CStr(Ano) + "," + Right$(MskFim.Text, 2) + "," + Left$(MskFim.Text, 2) + ")"
            MdiPrincipal.Report1.SelectionFormula = MdiPrincipal.Report1.SelectionFormula + " AND Date(" & Ano & ",Month({Clientes.clie_dt_nascimento}),Day({Clientes.clie_dt_nascimento})) >= Date(" + CStr(Ano) + "," + Right$(MskInicio.Text, 2) + "," + Left$(MskInicio.Text, 2) + ")"
            TemCondicao = True
            FiltroPeriodo = "Período: " & Format$(MskInicio.Text, "dd/mm") & " a " & Format$(MskFim.Text, "dd/mm")
        ElseIf IsDate(MskInicio.Text) And Not IsDate(MskFim.Text) Then
            MdiPrincipal.Report1.SelectionFormula = "Date(" & Ano & ",Month({Clientes.clie_dt_nascimento}),Day({Clientes.clie_dt_nascimento})) >= Date(" + CStr(Ano) + "," + Right$(MskInicio.Text, 2) + "," + Left$(MskInicio.Text, 2) + ")"
            TemCondicao = True
            FiltroPeriodo = "Período: A partir de " & Format$(MskInicio.Text, "dd/mm")
        ElseIf Not IsDate(MskInicio.Text) And IsDate(MskFim.Text) Then
            MdiPrincipal.Report1.SelectionFormula = "Date(" & Ano & ",Month({Clientes.clie_dt_nascimento}),Day({Clientes.clie_dt_nascimento})) <= Date(" + CStr(Ano) + "," + Right$(MskFim.Text, 2) + "," + Left$(MskFim.Text, 2) + ")"
            TemCondicao = True
            FiltroPeriodo = "Período: Até " & Format$(MskFim.Text, "dd/mm")
        Else
            FiltroPeriodo = "Período: Geral"
        End If
    End If
        
    TemCondicao = False
    If XOrigem = "RelClientesClass" Or XOrigem = "RelClientesOA" Then
        'Classificação
        If Trim$(CboStatus.Text) <> "" Then
            If TemCondicao Then
                MdiPrincipal.Report1.SelectionFormula = MdiPrincipal.Report1.SelectionFormula + " AND uppercase({StatusCliente.stat_tx_status}) LIKE '" & UCase$(Trim(CboStatus.Text)) & "' "
            Else
                MdiPrincipal.Report1.SelectionFormula = "uppercase({StatusCliente.stat_tx_status}) LIKE '" & UCase$(Trim(CboStatus.Text)) & "' "
                TemCondicao = True
            End If
            FiltroStatus = "Classificação: " & Trim$(CboStatus.Text)
        Else
            FiltroStatus = "Classificação: Geral"
        End If
    End If
    
    If XOrigem = "RelClientesAniver" Then
        MdiPrincipal.Report1.Formulas(0) = "Periodo = """ + FiltroPeriodo + """"
    Else
        MdiPrincipal.Report1.Formulas(0) = "Status = """ + FiltroStatus + """"
    End If
    
    MdiPrincipal.Report1.Action = 0
    FrmRelBalcao.MousePointer = vbDefault
    MdiPrincipal.Report1.SelectionFormula = ""
    
    
    MdiPrincipal.Report1.Formulas(0) = ""
    
    
End Sub




Private Sub Form_Activate()
     Set Formulario = FrmRelBalcao
End Sub

Private Sub Form_Load()
    ManutencaoJanelasAtivas "I", "FrmRelBalcao"
    
    If XOrigem = "RelClientesClass" Or XOrigem = "RelClientesOA" Then
        ConectarControleDados DatStatus, "SELECT * FROM StatusCliente ORDER BY stat_tx_status", Estatico
        FraAniversarios.Enabled = False
        FraAniversarios.Visible = False
        FraClientesClass.Enabled = True
        FraClientesClass.Visible = True
        FraClientesClass.Top = 105
        CmdImprimir.Top = 1440
        CmdCancelar.Top = 1440
        FrmRelBalcao.Height = 2340
        If XOrigem = "RelClientesClass" Then
            FrmRelBalcao.Caption = "Relação de Clientes por Classificação"
        ElseIf XOrigem = "RelClientesOA" Then
            FrmRelBalcao.Caption = "Relação de Clientes por Ordem Alfabética"
        End If
        
     ElseIf XOrigem = "RelClientesAniver" Then
        FraClientesClass.Enabled = False
        FraClientesClass.Visible = False
        FraAniversarios.Enabled = True
        FraAniversarios.Visible = True
        CmdImprimir.Top = 970
        CmdCancelar.Top = 970
        FrmRelBalcao.Height = 1845
        FrmRelBalcao.Caption = "Relação de Aniversariantes"
        FraAniversarios.Caption = "Período (Mês/Ano Nascimento)"
     End If
    
End Sub










Private Sub MskFim_KeyPress(KeyAscii As Integer)
    If (Not Digito(KeyAscii)) And KeyAscii <> 8 And KeyAscii <> 44 Then
        KeyAscii = 0
    End If
End Sub


Private Sub MskInicio_KeyPress(KeyAscii As Integer)
    If (Not Digito(KeyAscii)) And KeyAscii <> 8 And KeyAscii <> 44 Then
        KeyAscii = 0
    End If
End Sub


