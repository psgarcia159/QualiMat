VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "msmask32.ocx"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmRelBalContOperacao 
   BorderStyle     =   1  'Fixed Single
   Caption         =   "Balancete Contabil por Operação"
   ClientHeight    =   2655
   ClientLeft      =   2085
   ClientTop       =   2175
   ClientWidth     =   8910
   Icon            =   "FrmRelBalContOperacao.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2655
   ScaleWidth      =   8910
   StartUpPosition =   2  'CenterScreen
   Begin VB.CommandButton CmdCancelar 
      Caption         =   "&Cancelar"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   7440
      TabIndex        =   10
      Top             =   2160
      Width           =   1335
   End
   Begin VB.CommandButton CmdImprimir 
      Caption         =   "&Imprimir"
      BeginProperty Font 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   375
      Left            =   5760
      TabIndex        =   9
      Top             =   2160
      Width           =   1335
   End
   Begin VB.Frame FraPrincipal 
      Height          =   1965
      Left            =   128
      TabIndex        =   0
      Top             =   60
      Width           =   8655
      Begin VB.Frame FraApresentaNatureza 
         Caption         =   " Apresenta Totais das Naturezas de  Operação"
         Enabled         =   0   'False
         ForeColor       =   &H00800000&
         Height          =   615
         Left            =   4080
         TabIndex        =   11
         Top             =   2520
         Visible         =   0   'False
         Width           =   4455
         Begin VB.OptionButton OptNatOperSim 
            Caption         =   "&Sim"
            ForeColor       =   &H00800000&
            Height          =   315
            Left            =   240
            TabIndex        =   13
            Top             =   200
            Width           =   735
         End
         Begin VB.OptionButton OptNatOperNat 
            Caption         =   "&Não"
            ForeColor       =   &H00800000&
            Height          =   315
            Left            =   960
            TabIndex        =   12
            Top             =   200
            Value           =   -1  'True
            Width           =   735
         End
      End
      Begin VB.Frame FraValores 
         Caption         =   " Valores Indexados "
         ForeColor       =   &H00000000&
         Height          =   615
         Left            =   120
         TabIndex        =   1
         Top             =   1200
         Width           =   1815
         Begin VB.OptionButton OptIndexNao 
            Caption         =   "&Não"
            ForeColor       =   &H00000000&
            Height          =   315
            Left            =   960
            TabIndex        =   3
            Top             =   200
            Value           =   -1  'True
            Width           =   735
         End
         Begin VB.OptionButton OptIndexSim 
            Caption         =   "&Sim"
            ForeColor       =   &H00000000&
            Height          =   315
            Left            =   240
            TabIndex        =   2
            Top             =   200
            Width           =   735
         End
      End
      Begin VB.Frame FraAniversarios 
         Caption         =   "Período:"
         ForeColor       =   &H00000000&
         Height          =   615
         Left            =   4080
         TabIndex        =   4
         Top             =   1200
         Width           =   4455
         Begin MSComCtl2.DTPicker DtpInicio 
            Height          =   315
            Left            =   720
            TabIndex        =   6
            Top             =   200
            Width           =   1575
            _ExtentX        =   2778
            _ExtentY        =   556
            _Version        =   393216
            CheckBox        =   -1  'True
            Format          =   24641537
            CurrentDate     =   37426
         End
         Begin MSComCtl2.DTPicker DtpFim 
            Height          =   315
            Left            =   2760
            TabIndex        =   8
            Top             =   200
            Width           =   1575
            _ExtentX        =   2778
            _ExtentY        =   556
            _Version        =   393216
            CheckBox        =   -1  'True
            CustomFormat    =   "MM/yyyy"
            Format          =   24641537
            CurrentDate     =   37426
         End
         Begin VB.Label Label4 
            Alignment       =   2  'Center
            AutoSize        =   -1  'True
            Caption         =   "Início:"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   120
            TabIndex        =   5
            Top             =   260
            Width           =   465
         End
         Begin VB.Label Label2 
            Alignment       =   2  'Center
            AutoSize        =   -1  'True
            Caption         =   "Fim:"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   2400
            TabIndex        =   7
            Top             =   260
            Width           =   315
         End
      End
      Begin Threed.SSPanel PanCategoria 
         Height          =   465
         Left            =   120
         TabIndex        =   14
         Top             =   700
         Width           =   8355
         _Version        =   65536
         _ExtentX        =   14737
         _ExtentY        =   820
         _StockProps     =   15
         BackColor       =   12632256
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Begin MSDataListLib.DataCombo CboCategoria 
            Bindings        =   "FrmRelBalContOperacao.frx":2AFA
            Height          =   330
            Left            =   3600
            TabIndex        =   15
            Top             =   80
            Width           =   4095
            _ExtentX        =   7223
            _ExtentY        =   582
            _Version        =   393216
            Style           =   2
            ListField       =   "DESCCOMBO"
            BoundColumn     =   "cate_cd_Estruturado"
            Text            =   "CboCategoria"
            BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
               Name            =   "Courier New"
               Size            =   8.25
               Charset         =   0
               Weight          =   400
               Underline       =   0   'False
               Italic          =   0   'False
               Strikethrough   =   0   'False
            EndProperty
         End
         Begin MSMask.MaskEdBox MskCategoria 
            Height          =   315
            Left            =   1200
            TabIndex        =   16
            Top             =   80
            Width           =   2295
            _ExtentX        =   4048
            _ExtentY        =   556
            _Version        =   393216
            MaxLength       =   20
            Mask            =   "XXXXXXXXXXXXXXXXXXXX"
            PromptChar      =   " "
         End
         Begin Threed.SSCommand CmdLimpaCategoria 
            Height          =   315
            Left            =   7800
            TabIndex        =   17
            Top             =   80
            Width           =   390
            _Version        =   65536
            _ExtentX        =   688
            _ExtentY        =   556
            _StockProps     =   78
            MouseIcon       =   "FrmRelBalContOperacao.frx":2B15
            Picture         =   "FrmRelBalContOperacao.frx":2F67
         End
         Begin VB.Label LblCategoria 
            Alignment       =   1  'Right Justify
            AutoSize        =   -1  'True
            BackColor       =   &H00C0C0C0&
            Caption         =   "Categoria:"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   405
            TabIndex        =   18
            Top             =   140
            Width           =   720
         End
      End
      Begin Threed.SSPanel PanAlmoxarifado 
         Height          =   465
         Left            =   120
         TabIndex        =   19
         Top             =   200
         Width           =   8355
         _Version        =   65536
         _ExtentX        =   14737
         _ExtentY        =   829
         _StockProps     =   15
         BackColor       =   12632256
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Begin Threed.SSCommand CmdLimpaAlmoxarifado 
            Height          =   315
            Left            =   7800
            TabIndex        =   20
            Top             =   80
            Width           =   390
            _Version        =   65536
            _ExtentX        =   688
            _ExtentY        =   556
            _StockProps     =   78
            MouseIcon       =   "FrmRelBalContOperacao.frx":3079
            Picture         =   "FrmRelBalContOperacao.frx":34CB
         End
         Begin MSDataListLib.DataCombo CboAlmoxarifado 
            Bindings        =   "FrmRelBalContOperacao.frx":35DD
            Height          =   315
            Left            =   2400
            TabIndex        =   21
            Top             =   80
            Width           =   5295
            _ExtentX        =   9340
            _ExtentY        =   556
            _Version        =   393216
            Style           =   2
            ListField       =   "cere_Tx_Descricao"
            BoundColumn     =   "cere_cd_Estruturado"
            Text            =   ""
         End
         Begin MSMask.MaskEdBox MskAlmoxarifado 
            Height          =   315
            Left            =   1200
            TabIndex        =   22
            Top             =   80
            Width           =   1095
            _ExtentX        =   1931
            _ExtentY        =   556
            _Version        =   393216
            PromptChar      =   " "
         End
         Begin VB.Label LblAlmoxarifado 
            Alignment       =   1  'Right Justify
            Caption         =   "Almoxarifado:"
            ForeColor       =   &H00000000&
            Height          =   195
            Left            =   120
            TabIndex        =   23
            Top             =   140
            Width           =   945
         End
      End
   End
   Begin MSAdodcLib.Adodc DatAlmoxarifado 
      Height          =   330
      Left            =   360
      Top             =   4920
      Visible         =   0   'False
      Width           =   2295
      _ExtentX        =   4048
      _ExtentY        =   582
      ConnectMode     =   0
      CursorLocation  =   3
      IsolationLevel  =   -1
      ConnectionTimeout=   15
      CommandTimeout  =   30
      CursorType      =   3
      LockType        =   3
      CommandType     =   8
      CursorOptions   =   0
      CacheSize       =   50
      MaxRecords      =   0
      BOFAction       =   0
      EOFAction       =   0
      ConnectStringType=   1
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   ""
      OLEDBString     =   ""
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   ""
      Caption         =   "DatAlmoxarifado"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _Version        =   393216
   End
   Begin MSAdodcLib.Adodc DatCategoria 
      Height          =   330
      Left            =   2760
      Top             =   4920
      Visible         =   0   'False
      Width           =   2295
      _ExtentX        =   4048
      _ExtentY        =   582
      ConnectMode     =   0
      CursorLocation  =   3
      IsolationLevel  =   -1
      ConnectionTimeout=   15
      CommandTimeout  =   30
      CursorType      =   3
      LockType        =   3
      CommandType     =   8
      CursorOptions   =   0
      CacheSize       =   50
      MaxRecords      =   0
      BOFAction       =   0
      EOFAction       =   0
      ConnectStringType=   1
      Appearance      =   1
      BackColor       =   -2147483643
      ForeColor       =   -2147483640
      Orientation     =   0
      Enabled         =   -1
      Connect         =   ""
      OLEDBString     =   ""
      OLEDBFile       =   ""
      DataSourceName  =   ""
      OtherAttributes =   ""
      UserName        =   ""
      Password        =   ""
      RecordSource    =   ""
      Caption         =   "DatCategoria"
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "MS Sans Serif"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _Version        =   393216
   End
End
Attribute VB_Name = "FrmRelBalContOperacao"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim XFT_ALMOXARIFADO As String
Private Sub CboAlmoxarifado_Change()
    If CboAlmoxarifado.Text <> "" Then
        DatAlmoxarifado.Recordset.Bookmark = CboAlmoxarifado.SelectedItem
        MskAlmoxarifado.Mask = ""
        MskAlmoxarifado.Text = DatAlmoxarifado.Recordset.Fields("cere_cd_Estruturado")
        MskAlmoxarifado.Mask = pPCRmascara
    Else
        MskAlmoxarifado.Mask = ""
        MskAlmoxarifado.Text = ""
        MskAlmoxarifado.Mask = pPCRmascara
    End If
End Sub
Private Sub CboCategoria_Change()
    Dim XLI_NIVELCAT As Integer
    Dim XLT_NIVELCAT As String
    Dim XLT_NIVELMAT As String
    If CboCategoria.Text <> "" Then
        DatCategoria.Recordset.Bookmark = CboCategoria.SelectedItem
        MskCategoria.PromptInclude = False
        MskCategoria.Text = DatCategoria.Recordset.Fields("cate_cd_Estruturado")
        MskCategoria.PromptInclude = True
    Else
        MskCategoria.Mask = ""
        MskCategoria.Text = ""
        MskCategoria.Mask = pCategoriaMascara
    End If
End Sub
Private Sub CmdCancelar_Click()
    Unload Me
End Sub
Private Sub CmdImprimir_Click()
    'variaveis
    Dim XLT_CONSULTA        As String
    Dim XLL_CODMOEDA        As Integer
    Dim XLO_MOEDA           As ADODB.Recordset
    
    Dim XLT_TEXTOPERIODO    As String
    Dim XLT_FILTRPERIODO    As String
    Dim XLT_FILTRPERSALD    As String
    
    Dim XLT_TEXTOALMOXAR    As String
    Dim XLT_FILTRALMOXAR    As String
    
    Dim XLT_TEXTOCATEGOR    As String
    Dim XLT_FILTRCATEGOR    As String
    Dim XLT_CODESTRUTURA    As String
    Dim XLI_POSICAONIVEL    As Integer
    Dim XLO_CATEGORIA       As Object
    Dim XLI_TAMANHO         As Integer
    
    Dim XLT_TEXTOMATERIA    As String
    Dim XLT_FILTRMATERIA    As String
    
    Screen.MousePointer = vbHourglass
    

    'SELECIONA MOEDA PADRAO
    XGT_SQL = "SELECT moed_cd_CodMoeda FROM Moedas WHERE moed_tx_padrao='s'"
    SubQOpenRecordset XLO_MOEDA, XGT_SQL, Estatico
    If Not XLO_MOEDA.EOF Then
        XLL_CODMOEDA = XLO_MOEDA!moed_cd_CodMoeda
    End If
    XLO_MOEDA.Close
        
    'categoria
    If CboCategoria.BoundText <> "" Then
        XLT_FILTRCATEGOR = ""
        XLI_TAMANHO = Len(Trim(MskCategoria.Text))
        XLI_POSICAONIVEL = 0
        'For XGI_INDICE = 1 To CboNivel.BoundText
        XLI_POSICAONIVEL = InStr(XLI_POSICAONIVEL + 1, DatCategoria.Recordset.Fields("cate_cd_Estruturado"), ".")
        XLT_CODESTRUTURA = Left(DatCategoria.Recordset.Fields("cate_cd_Estruturado"), XLI_POSICAONIVEL)
        XGT_SQL = "SELECT * FROM Categorias WHERE (LEFT(cate_cd_Estruturado," & Len(XLT_CODESTRUTURA) & _
                           ") = '" & XLT_CODESTRUTURA & "') AND (cate_cd_UltNivel=1)"
        SubQOpenRecordset XLO_CATEGORIA, XGT_SQL, Estatico
        If XLT_FILTRCATEGOR = "" Then
            XLT_FILTRCATEGOR = " AND (LEFT(ConsESTRelCategoria.cate_cd_Estruturado," & _
            XLI_TAMANHO & ")='" & Left(XLO_CATEGORIA.Fields("cate_cd_Estruturado"), XLI_TAMANHO) & "' "
        Else
            XLT_FILTRCATEGOR = XLT_FILTRCATEGOR & _
            " OR LEFT(ConsESTRelCategoria.cate_cd_Estruturado," & XLI_TAMANHO & ")='" & _
            Left(XLO_CATEGORIA.Fields("cate_cd_Estruturado"), XLI_TAMANHO) & "' "
        End If
        XLO_CATEGORIA.Close
        'Next
        XLT_TEXTOCATEGOR = "Categoria: " & CboCategoria.Text
        XLT_FILTRCATEGOR = XLT_FILTRCATEGOR & ")"
    Else
        XLT_TEXTOCATEGOR = "Categoria: Geral"
        XLT_FILTRCATEGOR = ""
    End If
    
    'cria A QUERY categoria
    XGT_SQL = "SELECT * FROM ConsESTRelCategoria WHERE empr_cd_empresa=" & PCodEmpresa
    XGT_SQL = XGT_SQL & XLT_FILTRCATEGOR
    
    'abre a query
    SubQOpenRecordset XGO_QUERYREL, XGT_SQL, Estatico
    
    'verifica moeda
    If FunTipoMoeda() = "D" Then
        XLT_CONSULTA = "ConsESTRelBalancoDia"
    Else
        XLT_CONSULTA = "ConsESTRelBalancoMes"
    End If
    
    'PERIODO PARA ENTRADAS E SAIDAS
    If FunNulo(DtpInicio.Value) <> "" And FunNulo(DtpFim.Value) <> "" Then
        XLT_TEXTOPERIODO = "Período: " & Format(DtpInicio.Value, "dd/MM/yy") & _
                            " a " & Format(DtpFim.Value, "dd/MM/yy")
        XLT_FILTRPERIODO = " AND (" & XLT_CONSULTA & ".Movimento >= " & FunNuloData(DtpInicio.Value, NomeSgbd) & _
                           " AND  " & XLT_CONSULTA & ".Movimento <= " & FunNuloData(DtpFim.Value, NomeSgbd) & ")"

    ElseIf FunNulo(DtpInicio.Value) <> "" And FunNulo(DtpFim.Value) = "" Then
        XLT_TEXTOPERIODO = "Período: A partir de " & Format$(DtpInicio.Value, "dd/MM/YY")
        XLT_FILTRPERIODO = " AND (" & XLT_CONSULTA & ".Movimento >= " & FunNuloData(DtpInicio.Value, NomeSgbd) & ")"

    ElseIf FunNulo(DtpInicio.Value) = "" And FunNulo(DtpFim.Value) <> "" Then
        XLT_TEXTOPERIODO = "Período: Até " & Format$(DtpFim.Value, "dd/MM/YY")
        XLT_FILTRPERIODO = " AND (" & XLT_CONSULTA & ".Movimento <= " & FunNuloData(DtpFim.Value, NomeSgbd) & ")"

    ElseIf FunNulo(DtpInicio.Value) = "" And FunNulo(DtpFim.Value) = "" Then
        XLT_TEXTOPERIODO = "Período: Geral"
        XLT_FILTRPERIODO = ""
    End If

    'PERIODO PARA SALDO
    If FunNulo(DtpInicio.Value) <> "" Then
        XLT_FILTRPERSALD = " AND (" & XLT_CONSULTA & ".Movimento <= " & FunNuloData(DtpInicio.Value, NomeSgbd) & ")"
    Else
        XLT_FILTRPERSALD = " AND (" & XLT_CONSULTA & ".Movimento <= " & FunNuloData("01/01/0001", NomeSgbd) & ")"
    End If
    
    'almoxarifado
    If CboAlmoxarifado.BoundText <> "" Then
        XLT_FILTRALMOXAR = " AND (" & XLT_CONSULTA & ".PcrEntrada = '" & DatAlmoxarifado.Recordset.Fields("cere_cd_Pcr") & "')"
        XLT_TEXTOALMOXAR = "Almoxarifado: " & CboAlmoxarifado.Text
    Else
        XLT_FILTRALMOXAR = ""
        XLT_TEXTOALMOXAR = ""
    End If
    
    'ABRE QUERY DE SALDO ANTERIOR
    XGT_SQL = "SELECT * FROM " & XLT_CONSULTA & " WHERE empr_cd_Empresa = " & _
    PCodEmpresa & "and (moed_cd_CodMoeda=" & XLL_CODMOEDA & ")"
    XGT_SQL = XGT_SQL & XLT_FILTRPERSALD & XLT_FILTRALMOXAR
    SubQOpenRecordset XGO_QUERYSAL, XGT_SQL, Estatico
    
    'ABRE QUERY DE ENTRADA E SAIDA
    XGT_SQL = "SELECT * FROM " & XLT_CONSULTA & " WHERE empr_cd_Empresa = " & _
    PCodEmpresa & "and (moed_cd_CodMoeda=" & XLL_CODMOEDA & ")"
    XGT_SQL = XGT_SQL & XLT_FILTRPERIODO & XLT_FILTRALMOXAR
    SubQOpenRecordset XGO_QUERYBAL, XGT_SQL, Estatico
    
    'abre query cabecalho
    XGT_SQL = "SELECT * FROM Empresas WHERE empr_cd_Empresa = " & PCodEmpresa
    SubQOpenRecordset XGO_QUERYCAB, XGT_SQL, Estatico
    
    'ABRE O RELATORIO
    FrmVisRelatorios.Caption = "Balancete Contabil por Operação"
    Set XGR_APLICACAO = New CRAXDRT.Application
    Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(XGT_DirSistema + "\Relatorios\RelBalContOperacao.rpt")
    XGR_RELATORIO.Database.SetDataSource XGO_QUERYREL, 3, 1
    
    'codigo da empresa
    XGR_RELATORIO.FormulaFields.GetItemByName("CodEmpresa").Text = Chr(34) & PCodEmpresa & Chr(34)

    'periodo
    XGR_RELATORIO.FormulaFields.GetItemByName("Periodo").Text = Chr(34) & XLT_TEXTOPERIODO & Chr(34)

    'Almoxarifado
    If FunNulo(XLT_TEXTOALMOXAR) <> "" Then
        XGR_RELATORIO.FormulaFields.GetItemByName("Almoxarifado").Text = Chr(34) & XLT_TEXTOALMOXAR & Chr(34)
    End If

    'Categoria
    XGR_RELATORIO.FormulaFields.GetItemByName("Categoria").Text = Chr(34) & XLT_TEXTOCATEGOR & Chr(34)
    
    'data inicio
    If FunNulo(DtpInicio.Value) <> "" Then
        XGR_RELATORIO.FormulaFields.GetItemByName("DtInicio").Text = Chr(34) & DtpInicio.Value & Chr(34)
    Else
        XGR_RELATORIO.FormulaFields.GetItemByName("DtInicio").Text = Chr(34) & "01/01/0001" & Chr(34)
    End If
    
    'Valor Indexado
    If OptIndexSim.Value = True Then
        XGR_RELATORIO.FormulaFields.GetItemByName("Indexado").Text = Chr(34) & "S" & Chr(34)
        XGR_RELATORIO.FormulaFields.GetItemByName("Indexador").Text = Chr(34) & "Valores em " & funNomeMoeda() & Chr(34)
    Else
        XGR_RELATORIO.FormulaFields.GetItemByName("Indexado").Text = Chr(34) & "N" & Chr(34)
        XGR_RELATORIO.FormulaFields.GetItemByName("Indexador").Text = Chr(34) & "Valores em Moeda Nacional" & Chr(34)
    End If

    'abre sub relatorios
    FrmVisRelatorios.SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_QUERYCAB, "Empresas"
    FrmVisRelatorios.SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_QUERYSAL, "ConsESTRelBalancoSaldo"
    FrmVisRelatorios.SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_QUERYBAL, "ConsESTRelBalancoEntSai"
    
    'APRESENTA relatorio principal
    FrmVisRelatorios.SubVerRelatorio XGR_RELATORIO, ""
    
    Screen.MousePointer = vbDefault
End Sub
Private Sub CmdLimpaAlmoxarifado_Click()
    CboAlmoxarifado.BoundText = ""
End Sub

Private Sub CmdLimpaCategoria_Click()
    CboCategoria.BoundText = ""
End Sub

Private Sub Form_Activate()
    Dim XLT_ALMOXARIFADO
    
    Set Formulario = FrmRelBalContOperacao
    
    'verifica se cr do usuario é almoxarifado
    XLT_ALMOXARIFADO = funAlmoxarifadoOper(func_cd_operador)
    If XLT_ALMOXARIFADO <> "0" Then
        CboAlmoxarifado.BoundText = XLT_ALMOXARIFADO
    Else
        CboAlmoxarifado.BoundText = XFT_ALMOXARIFADO
    End If
End Sub
Private Sub Form_Load()
    Set Formulario = FrmRelBalContOperacao
    
    'carrega almoxarifados
    XGT_SQL = "SELECT * FROM CentroResultados WHERE empr_cd_Empresa=" & PCodEmpresa & _
              " AND cere_bl_ContrAlmoxarifado='S'"
    subConectarControleDadosNV DatAlmoxarifado, XGT_SQL, Estatico

    'PEGA O ALMOXARIFADO CENTRAL
    DatAlmoxarifado.Recordset.Filter = "cere_bl_AlmoxCentral='S'"
    XFT_ALMOXARIFADO = DatAlmoxarifado.Recordset!cere_cd_estruturado
    DatAlmoxarifado.Recordset.Filter = ""
    CboAlmoxarifado.BoundText = ""
    MskAlmoxarifado.Mask = ""
    MskAlmoxarifado.Text = ""
    MskAlmoxarifado.Mask = pPCRmascara
    
    'carrega categorias
    XGT_SQL = "SELECT * FROM ConsGENCatCombo WHERE cate_cd_UltNivel=1 ORDER BY cate_cd_Estruturado"
    subConectarControleDadosNV DatCategoria, XGT_SQL, Estatico
    CboCategoria.BoundText = ""
    MskCategoria.Mask = ""
    MskCategoria.Text = ""
    MskCategoria.Mask = pCategoriaMascara
       
    DtpInicio.Value = "01/" & Format(Date, "MM/YYYY")
    DtpFim.Value = Date
    
End Sub
Private Sub MskAlmoxarifado_GotFocus()
    subSelecionaMSK MskAlmoxarifado
End Sub
Private Sub MskAlmoxarifado_LostFocus()
    MskAlmoxarifado.PromptInclude = False
    If Len(Trim(MskAlmoxarifado.Text)) <> 0 Then
        MskAlmoxarifado.Text = Format(MskAlmoxarifado.Text, Replace(pPCRmascara, "9", "0"))
        MskAlmoxarifado.PromptInclude = True
        CboAlmoxarifado.BoundText = MskAlmoxarifado.Text
        If CboAlmoxarifado.Text = "" Then
            MsgBox "Não existe Centro de Custo com este código.", vbCritical + vbOKOnly, "ATENÇÃO"
        End If
    End If
    MskAlmoxarifado.PromptInclude = True
End Sub
Private Sub MskCategoria_GotFocus()
    subSelecionaMSK MskCategoria
End Sub
Private Sub MskCategoria_LostFocus()
    MskCategoria.PromptInclude = False
    If Len(Trim(MskCategoria.Text)) <> 0 Then
        MskCategoria.PromptInclude = True
        CboCategoria.BoundText = MskCategoria.Text
        If CboCategoria.Text = "" Then
            MsgBox "Não existe Categoria com este código.", vbCritical + vbOKOnly, "ATENÇÃO"
        End If
    End If
    MskCategoria.PromptInclude = True
End Sub


