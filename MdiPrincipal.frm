VERSION 5.00
Object = "{F9043C88-F6F2-101A-A3C9-08002B2F49FB}#1.2#0"; "COMDLG32.OCX"
Object = "{6B7E6392-850A-101B-AFC0-4210102A8DA7}#1.3#0"; "comctl32.ocx"
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{6FBA474E-43AC-11CE-9A0E-00AA0062BB4C}#1.0#0"; "SYSINFO.OCX"
Begin VB.MDIForm MdiPrincipal 
   BackColor       =   &H80000004&
   Caption         =   "QUALIMAT"
   ClientHeight    =   4995
   ClientLeft      =   450
   ClientTop       =   2745
   ClientWidth     =   11400
   Icon            =   "MdiPrincipal.frx":0000
   LinkTopic       =   "MDIForm1"
   LockControls    =   -1  'True
   NegotiateToolbars=   0   'False
   WindowState     =   2  'Maximized
   Begin ComctlLib.Toolbar BarraFerramentas 
      Align           =   1  'Align Top
      Height          =   420
      Left            =   0
      TabIndex        =   2
      Top             =   0
      Width           =   11400
      _ExtentX        =   20108
      _ExtentY        =   741
      ButtonWidth     =   635
      ButtonHeight    =   582
      Appearance      =   1
      ImageList       =   "ListaImagens"
      _Version        =   327682
      BeginProperty Buttons {0713E452-850A-101B-AFC0-4210102A8DA7} 
         NumButtons      =   22
         BeginProperty Button1 {0713F354-850A-101B-AFC0-4210102A8DA7} 
            Key             =   ""
            Object.Tag             =   ""
            Style           =   3
            MixedState      =   -1  'True
         EndProperty
         BeginProperty Button2 {0713F354-850A-101B-AFC0-4210102A8DA7} 
            Key             =   "Materiais"
            Object.ToolTipText     =   "Materiais"
            Object.Tag             =   ""
            ImageIndex      =   1
         EndProperty
         BeginProperty Button3 {0713F354-850A-101B-AFC0-4210102A8DA7} 
            Key             =   "Cotacoes"
            Object.ToolTipText     =   "Cotações"
            Object.Tag             =   ""
            ImageIndex      =   2
         EndProperty
         BeginProperty Button4 {0713F354-850A-101B-AFC0-4210102A8DA7} 
            Key             =   ""
            Object.Tag             =   ""
            Style           =   3
            MixedState      =   -1  'True
         EndProperty
         BeginProperty Button5 {0713F354-850A-101B-AFC0-4210102A8DA7} 
            Key             =   "RM"
            Object.ToolTipText     =   "Requisição de Materiais"
            Object.Tag             =   ""
            ImageIndex      =   3
         EndProperty
         BeginProperty Button6 {0713F354-850A-101B-AFC0-4210102A8DA7} 
            Key             =   ""
            Object.Tag             =   ""
            Style           =   3
            MixedState      =   -1  'True
         EndProperty
         BeginProperty Button7 {0713F354-850A-101B-AFC0-4210102A8DA7} 
            Key             =   "Compra"
            Object.ToolTipText     =   "Compra"
            Object.Tag             =   ""
            ImageIndex      =   4
         EndProperty
         BeginProperty Button8 {0713F354-850A-101B-AFC0-4210102A8DA7} 
            Key             =   "Consumo"
            Object.ToolTipText     =   "Consumo"
            Object.Tag             =   ""
            ImageIndex      =   5
         EndProperty
         BeginProperty Button9 {0713F354-850A-101B-AFC0-4210102A8DA7} 
            Key             =   "DevConsumo"
            Object.ToolTipText     =   "Devolução de Consumo"
            Object.Tag             =   ""
            ImageIndex      =   6
         EndProperty
         BeginProperty Button10 {0713F354-850A-101B-AFC0-4210102A8DA7} 
            Key             =   "Transferencia"
            Object.ToolTipText     =   "Transferência"
            Object.Tag             =   ""
            ImageIndex      =   7
         EndProperty
         BeginProperty Button11 {0713F354-850A-101B-AFC0-4210102A8DA7} 
            Key             =   "Inventario"
            Object.ToolTipText     =   "Levantamento Físico para Inventário"
            Object.Tag             =   ""
            ImageIndex      =   8
         EndProperty
         BeginProperty Button12 {0713F354-850A-101B-AFC0-4210102A8DA7} 
            Key             =   ""
            Object.Tag             =   ""
            Style           =   3
            MixedState      =   -1  'True
         EndProperty
         BeginProperty Button13 {0713F354-850A-101B-AFC0-4210102A8DA7} 
            Key             =   "RelEntMat"
            Object.ToolTipText     =   "Entrada de Materiais Analítico"
            Object.Tag             =   ""
            ImageIndex      =   9
         EndProperty
         BeginProperty Button14 {0713F354-850A-101B-AFC0-4210102A8DA7} 
            Key             =   "RelSaiMat"
            Object.ToolTipText     =   "Saída de Materiais Analítico"
            Object.Tag             =   ""
            ImageIndex      =   10
         EndProperty
         BeginProperty Button15 {0713F354-850A-101B-AFC0-4210102A8DA7} 
            Key             =   "RelBalMat"
            Object.ToolTipText     =   "Balanço por Materiais"
            Object.Tag             =   ""
            ImageIndex      =   11
         EndProperty
         BeginProperty Button16 {0713F354-850A-101B-AFC0-4210102A8DA7} 
            Key             =   "RelPosFisica"
            Object.ToolTipText     =   "Posição Física"
            Object.Tag             =   ""
            ImageIndex      =   12
         EndProperty
         BeginProperty Button17 {0713F354-850A-101B-AFC0-4210102A8DA7} 
            Key             =   "ListMateriais"
            Object.ToolTipText     =   "Listagem de Materiais"
            Object.Tag             =   ""
            ImageIndex      =   13
         EndProperty
         BeginProperty Button18 {0713F354-850A-101B-AFC0-4210102A8DA7} 
            Key             =   ""
            Object.Tag             =   ""
            Style           =   3
            MixedState      =   -1  'True
         EndProperty
         BeginProperty Button19 {0713F354-850A-101B-AFC0-4210102A8DA7} 
            Key             =   "Impressoras"
            Object.ToolTipText     =   "Impressoras"
            Object.Tag             =   ""
            ImageIndex      =   15
         EndProperty
         BeginProperty Button20 {0713F354-850A-101B-AFC0-4210102A8DA7} 
            Key             =   ""
            Object.Tag             =   ""
            Style           =   3
            MixedState      =   -1  'True
         EndProperty
         BeginProperty Button21 {0713F354-850A-101B-AFC0-4210102A8DA7} 
            Key             =   "Sobre"
            Object.ToolTipText     =   "Sobre"
            Object.Tag             =   ""
            ImageIndex      =   14
         EndProperty
         BeginProperty Button22 {0713F354-850A-101B-AFC0-4210102A8DA7} 
            Key             =   "Sair"
            Object.Tag             =   "Sair"
            ImageIndex      =   16
         EndProperty
      EndProperty
      Begin VB.PictureBox Picture1 
         BorderStyle     =   0  'None
         Height          =   375
         HelpContextID   =   10
         Left            =   7110
         Picture         =   "MdiPrincipal.frx":08CA
         ScaleHeight     =   375
         ScaleWidth      =   1605
         TabIndex        =   5
         Top             =   15
         Width           =   1605
      End
      Begin Threed.SSPanel Label1 
         Height          =   420
         Left            =   8640
         TabIndex        =   4
         Top             =   0
         Width           =   1005
         _Version        =   65536
         _ExtentX        =   1764
         _ExtentY        =   741
         _StockProps     =   15
         Caption         =   "Não escreva a versão aqui."
         BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   400
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         BevelOuter      =   0
      End
      Begin VB.PictureBox p_hlp_indice 
         BorderStyle     =   0  'None
         Height          =   330
         Left            =   6540
         ScaleHeight     =   330
         ScaleWidth      =   390
         TabIndex        =   3
         Top             =   15
         Width           =   390
      End
   End
   Begin ComctlLib.StatusBar BarraStatus 
      Align           =   2  'Align Bottom
      Height          =   300
      Left            =   0
      TabIndex        =   1
      Top             =   4665
      Width           =   11400
      _ExtentX        =   20108
      _ExtentY        =   529
      SimpleText      =   ""
      _Version        =   327682
      BeginProperty Panels {0713E89E-850A-101B-AFC0-4210102A8DA7} 
         NumPanels       =   7
         BeginProperty Panel1 {0713E89F-850A-101B-AFC0-4210102A8DA7} 
            AutoSize        =   1
            Object.Width           =   10585
            MinWidth        =   10585
            Key             =   ""
            Object.Tag             =   ""
            Object.ToolTipText     =   "Mensagens do Sistema"
         EndProperty
         BeginProperty Panel2 {0713E89F-850A-101B-AFC0-4210102A8DA7} 
            AutoSize        =   1
            Object.Width           =   3069
            MinWidth        =   3069
            Key             =   ""
            Object.Tag             =   ""
            Object.ToolTipText     =   "Empresa Atual"
         EndProperty
         BeginProperty Panel3 {0713E89F-850A-101B-AFC0-4210102A8DA7} 
            Alignment       =   1
            AutoSize        =   1
            Object.Width           =   2822
            MinWidth        =   2822
            Key             =   ""
            Object.Tag             =   ""
            Object.ToolTipText     =   "Informações sobre o Banco de Dados"
         EndProperty
         BeginProperty Panel4 {0713E89F-850A-101B-AFC0-4210102A8DA7} 
            Style           =   1
            Alignment       =   1
            Enabled         =   0   'False
            Object.Width           =   970
            MinWidth        =   970
            TextSave        =   "CAPS"
            Key             =   ""
            Object.Tag             =   ""
            Object.ToolTipText     =   "Caps Lock"
         EndProperty
         BeginProperty Panel5 {0713E89F-850A-101B-AFC0-4210102A8DA7} 
            Style           =   2
            Alignment       =   1
            Object.Width           =   882
            MinWidth        =   882
            TextSave        =   "NUM"
            Key             =   ""
            Object.Tag             =   ""
            Object.ToolTipText     =   "Num Lock"
         EndProperty
         BeginProperty Panel6 {0713E89F-850A-101B-AFC0-4210102A8DA7} 
            Style           =   3
            Alignment       =   1
            Enabled         =   0   'False
            Object.Width           =   882
            MinWidth        =   882
            TextSave        =   "INS"
            Key             =   ""
            Object.Tag             =   ""
            Object.ToolTipText     =   "Modo Insert"
         EndProperty
         BeginProperty Panel7 {0713E89F-850A-101B-AFC0-4210102A8DA7} 
            Object.Width           =   3528
            MinWidth        =   3528
            Key             =   ""
            Object.Tag             =   ""
            Object.ToolTipText     =   "Usuário Atual"
         EndProperty
      EndProperty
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
   Begin ComctlLib.StatusBar StatusBar1 
      Align           =   2  'Align Bottom
      Height          =   30
      Left            =   0
      TabIndex        =   0
      Top             =   4965
      Width           =   11400
      _ExtentX        =   20108
      _ExtentY        =   53
      SimpleText      =   ""
      _Version        =   327682
      BeginProperty Panels {0713E89E-850A-101B-AFC0-4210102A8DA7} 
         NumPanels       =   1
         BeginProperty Panel1 {0713E89F-850A-101B-AFC0-4210102A8DA7} 
            Key             =   ""
            Object.Tag             =   ""
         EndProperty
      EndProperty
   End
   Begin MSComDlg.CommonDialog CdbImpressora 
      Left            =   150
      Top             =   1950
      _ExtentX        =   847
      _ExtentY        =   847
      _Version        =   393216
   End
   Begin SysInfoLib.SysInfo SysInfo1 
      Left            =   150
      Top             =   630
      _ExtentX        =   1005
      _ExtentY        =   1005
      _Version        =   393216
   End
   Begin ComctlLib.ImageList ListaImagens 
      Left            =   165
      Top             =   1290
      _ExtentX        =   1005
      _ExtentY        =   1005
      BackColor       =   -2147483643
      ImageWidth      =   16
      ImageHeight     =   16
      MaskColor       =   12632256
      _Version        =   327682
      BeginProperty Images {0713E8C2-850A-101B-AFC0-4210102A8DA7} 
         NumListImages   =   17
         BeginProperty ListImage1 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MdiPrincipal.frx":12CF
            Key             =   ""
         EndProperty
         BeginProperty ListImage2 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MdiPrincipal.frx":15E9
            Key             =   ""
         EndProperty
         BeginProperty ListImage3 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MdiPrincipal.frx":1903
            Key             =   ""
         EndProperty
         BeginProperty ListImage4 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MdiPrincipal.frx":1C1D
            Key             =   ""
         EndProperty
         BeginProperty ListImage5 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MdiPrincipal.frx":1F37
            Key             =   ""
         EndProperty
         BeginProperty ListImage6 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MdiPrincipal.frx":2251
            Key             =   ""
         EndProperty
         BeginProperty ListImage7 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MdiPrincipal.frx":256B
            Key             =   ""
         EndProperty
         BeginProperty ListImage8 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MdiPrincipal.frx":2745
            Key             =   ""
         EndProperty
         BeginProperty ListImage9 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MdiPrincipal.frx":2A5F
            Key             =   ""
         EndProperty
         BeginProperty ListImage10 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MdiPrincipal.frx":2D79
            Key             =   ""
         EndProperty
         BeginProperty ListImage11 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MdiPrincipal.frx":3093
            Key             =   ""
         EndProperty
         BeginProperty ListImage12 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MdiPrincipal.frx":38AD
            Key             =   ""
         EndProperty
         BeginProperty ListImage13 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MdiPrincipal.frx":3BC7
            Key             =   ""
         EndProperty
         BeginProperty ListImage14 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MdiPrincipal.frx":3EE1
            Key             =   ""
         EndProperty
         BeginProperty ListImage15 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MdiPrincipal.frx":3FF3
            Key             =   ""
         EndProperty
         BeginProperty ListImage16 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MdiPrincipal.frx":4105
            Key             =   ""
         EndProperty
         BeginProperty ListImage17 {0713E8C3-850A-101B-AFC0-4210102A8DA7} 
            Picture         =   "MdiPrincipal.frx":441F
            Key             =   ""
         EndProperty
      EndProperty
   End
   Begin VB.Menu MnuManut 
      Caption         =   "&Manutenção"
      Begin VB.Menu MnuFornecedores 
         Caption         =   "&Fornecedores"
      End
      Begin VB.Menu MnuCR 
         Caption         =   "C&entros de Custo"
      End
      Begin VB.Menu MnuContas 
         Caption         =   "Plano de C&ontas"
      End
      Begin VB.Menu MnuMansep01 
         Caption         =   "-"
      End
      Begin VB.Menu mnuManTabCategoria 
         Caption         =   "&Categorias"
      End
      Begin VB.Menu mnuManTabMaterias 
         Caption         =   "&Materiais"
      End
      Begin VB.Menu mnuManTabFabricantes 
         Caption         =   "&Fabricantes"
      End
      Begin VB.Menu mnuManTabIndexadores 
         Caption         =   "I&ndexadores"
      End
      Begin VB.Menu mnuManTabTipoDocumentos 
         Caption         =   "&Tipos de Documentos"
      End
      Begin VB.Menu mnuManTabNaturezaOperacao 
         Caption         =   "N&atureza da Operação"
      End
      Begin VB.Menu mnuManTabClasseABC 
         Caption         =   "Classificação A&BC"
      End
      Begin VB.Menu MnuMatOrc 
         Caption         =   "Materiais O&rçados"
      End
   End
   Begin VB.Menu MnuMovimentacoes 
      Caption         =   "M&ovimentações"
      Begin VB.Menu MnuRM 
         Caption         =   "&Requisição de Materiais"
      End
      Begin VB.Menu mnsusep 
         Caption         =   "-"
      End
      Begin VB.Menu mnuMoviEntrCompra 
         Caption         =   "&Compra"
      End
      Begin VB.Menu mnuMoviEntrDoacao 
         Caption         =   "&Doação"
      End
      Begin VB.Menu mnuMoviEntrConsignacao 
         Caption         =   "C&onsignação"
      End
      Begin VB.Menu mnuMovSepar01 
         Caption         =   "-"
      End
      Begin VB.Menu mnuMovSaiAplicação 
         Caption         =   "Con&sumo"
      End
      Begin VB.Menu mnuMovSaidevForn 
         Caption         =   "De&volução Fornecedor"
      End
      Begin VB.Menu mnuMoviEntrConsFaturamento 
         Caption         =   "&Faturamento Consignação"
      End
      Begin VB.Menu Mnusepar1 
         Caption         =   "-"
      End
      Begin VB.Menu MnuTransfGeral 
         Caption         =   "&Transferência"
      End
      Begin VB.Menu mnuMovSepar02 
         Caption         =   "-"
      End
      Begin VB.Menu mnuMovInvLevantFisico 
         Caption         =   "Levantamento Físico do &Inventário"
      End
      Begin VB.Menu mnuMovInvAjuEnt 
         Caption         =   "Ajuste de &Entrada"
      End
      Begin VB.Menu mnuMovInvAjuSai 
         Caption         =   "Ajuste de &Saída"
      End
      Begin VB.Menu mnuMovSepar04 
         Caption         =   "-"
      End
      Begin VB.Menu MnuCotacoes 
         Caption         =   "C&otações"
      End
   End
   Begin VB.Menu MnuCRel 
      Caption         =   "Consultas/&Relatórios"
      Begin VB.Menu MnuCRelListagem 
         Caption         =   "Relação de Materiais"
      End
      Begin VB.Menu MnuCRelEntrada 
         Caption         =   "&Entrada de Materiais"
         Begin VB.Menu MnuCRelEntrAnalitico 
            Caption         =   "&Analitico por Período"
         End
         Begin VB.Menu MnuCRelEntrContabil 
            Caption         =   "&Contábil"
         End
         Begin VB.Menu MnuCRelEntrSep1 
            Caption         =   "-"
         End
         Begin VB.Menu MnuCRelEntrCategoria 
            Caption         =   "Sintético por Categoria"
         End
         Begin VB.Menu MnuCRelEntrResumo 
            Caption         =   "Sintético por Período"
         End
         Begin VB.Menu MnuCRelEntrSep2 
            Caption         =   "-"
         End
         Begin VB.Menu MnuCRelNotasFiscais 
            Caption         =   "Notas &Fiscais"
         End
      End
      Begin VB.Menu MnuCRelSaida 
         Caption         =   "&Saída de Material"
         Begin VB.Menu MnuCRelSaidAnaliticoData 
            Caption         =   "Analítico por &Período"
         End
         Begin VB.Menu MnuCRelSaidAnaliticoCC 
            Caption         =   "Analítico por &Centro de Custo"
         End
         Begin VB.Menu MnuRelAnCat 
            Caption         =   "&Analítico por Categoria"
         End
         Begin VB.Menu MnuCRelSaid01 
            Caption         =   "-"
         End
         Begin VB.Menu MnuCRelSaidResumoCat 
            Caption         =   "Sintético por Categoria"
         End
         Begin VB.Menu MnuCRelSaidResumoCC 
            Caption         =   "Sintético por Centro de C&usto"
         End
         Begin VB.Menu MnuCRelSaidResumoData 
            Caption         =   "Sintético por &Período"
         End
      End
      Begin VB.Menu MnuItensNF 
         Caption         =   "Acompanhamento AF"
      End
      Begin VB.Menu MnuCRelBalancO 
         Caption         =   "&Balanço de Movimento"
         Begin VB.Menu MnuCRelBalAnalitico 
            Caption         =   "Analítico por &Material"
         End
         Begin VB.Menu MnuCRelBalData 
            Caption         =   "Analítico por &Data"
         End
         Begin VB.Menu sep1 
            Caption         =   "-"
         End
         Begin VB.Menu MnuRelHistMat 
            Caption         =   "&Histórico por Material"
         End
         Begin VB.Menu sep 
            Caption         =   "-"
         End
         Begin VB.Menu MnuCRelBalResPeriodo 
            Caption         =   "&Sintético por Material"
         End
         Begin VB.Menu MnuCRelBalResCategoria 
            Caption         =   "Sintético por &Categoria"
         End
      End
      Begin VB.Menu MnuCRelBalancetes 
         Caption         =   "Balancete Contábil"
      End
      Begin VB.Menu MnuCRelPosContabil 
         Caption         =   "&Posição Física do Estoque"
      End
      Begin VB.Menu MnuCRelPontRessu 
         Caption         =   "Ponto de &Ressuprimento Atingido"
      End
      Begin VB.Menu MnuCRelInventario 
         Caption         =   "&Inventário"
         Begin VB.Menu MnuCRelInvDivergencias 
            Caption         =   "&Divergências"
         End
         Begin VB.Menu MnuCRelInvFormulario 
            Caption         =   "&Formulário"
         End
      End
      Begin VB.Menu MnuCRelConsFaturar 
         Caption         =   "Consignações a Faturar"
      End
      Begin VB.Menu MnuCRelEstatisticos 
         Caption         =   "Estatísticos"
         Begin VB.Menu MnuCRelEstConsumoAnual 
            Caption         =   "Consumo Anual"
         End
         Begin VB.Menu MnuCRelEstRotatividade 
            Caption         =   "Rotatividade Anual"
         End
      End
      Begin VB.Menu MnuCRelFormRM 
         Caption         =   "Formulário de Requisição de Material"
      End
   End
   Begin VB.Menu MnuControle 
      Caption         =   "&Controle"
      Begin VB.Menu MnuAtualizar 
         Caption         =   "A&tualizar QualiMat"
      End
      Begin VB.Menu sepz 
         Caption         =   "-"
      End
      Begin VB.Menu MnuControleImpressora 
         Caption         =   "Configurar &Impressora"
      End
      Begin VB.Menu MnuControleSenhas 
         Caption         =   "&Usuários"
      End
      Begin VB.Menu MnuPadEmpresa 
         Caption         =   "&Padrões da Empresa"
      End
      Begin VB.Menu MnuAtiva 
         Caption         =   "&Alterar Empresa Ativa"
      End
      Begin VB.Menu MnuConBanco 
         Caption         =   "&Configurar Sistema"
      End
   End
   Begin VB.Menu MnuJanelas 
      Caption         =   "&Janelas"
      WindowList      =   -1  'True
   End
   Begin VB.Menu MnuFinalizar 
      Caption         =   "&Finalizar"
   End
   Begin VB.Menu MnuAjuda 
      Caption         =   "&Ajuda"
      Begin VB.Menu mnuContexto 
         Caption         =   "Contexto"
         Visible         =   0   'False
      End
      Begin VB.Menu MnuSepara01 
         Caption         =   "-"
         Visible         =   0   'False
      End
      Begin VB.Menu MnuSobre 
         Caption         =   "Sobre QualiEst"
      End
   End
End
Attribute VB_Name = "MdiPrincipal"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Private Declare Function Beep Lib "kernel32" (ByVal dwFreq As Long, ByVal dwDuration As Long) As Long

Option Explicit
Private Sub BarraFerramentas_ButtonClick(ByVal Button As ComctlLib.Button)
    Dim XFL_ALMOXARIFADO As Long
    BarraFerramentasPressionada = True
    If XGT_ALMOXARIFADOUSUARIO <> "" Then
        XFL_ALMOXARIFADO = XGT_ALMOXARIFADOUSUARIO
    ElseIf XGT_ALMOXARIFADOCENTRAL <> "" Then
        XFL_ALMOXARIFADO = XGT_ALMOXARIFADOCENTRAL
    Else
        MsgBox "O Centro de Custo não controla estoque e não há Almoxarifado Central definido, Favor definir.", vbInformation + vbOKOnly, "ATENÇÃO"
        If Me.Visible Then
            Unload Me
        End If
        Exit Sub
    End If
    Select Case Button.Key
        Case "Materiais"
            If Not FunVerifica_Permissao("TelaMateriais", "1") Then Exit Sub
            If Not funAlmoxarifadoCentral Then Exit Sub
            MdiPrincipal.MousePointer = vbHourglass
            TelaMateriais.Show
            MdiPrincipal.MousePointer = vbDefault
            If FunLocalizaJanelasAtivas("TelaMateriais") <> -1 Then
                TelaMateriais.SetFocus
            End If
        Case "Cotacoes"
            If Not FunVerifica_Permissao("TelaCotacoes", "1") Then Exit Sub
            MdiPrincipal.MousePointer = vbHourglass
            XFormulario = "MdiPrincipal"
            TelaCotacoes.Show 1
            MdiPrincipal.MousePointer = vbDefault
        Case "RM"
            If Not FunVerifica_Permissao("TelaRMs", "2") Then Exit Sub
            Chave = -1
            XInserir = "I"
            MdiPrincipal.MousePointer = vbHourglass
            FrmRM.XFT_CODALMOXARIFADO = Trim(Str(XFL_ALMOXARIFADO))
            FrmRM.Show 1
            MdiPrincipal.MousePointer = vbDefault
        Case "Compra"
            If Not FunVerifica_Permissao("TelaEntradaCompra", "2") Then Exit Sub
            If FunCotacao(CStr(Date)) Then
            'ABRE INCLUSAO DE ENTRADA
                Chave = -1
                XInserir = "I"
                MdiPrincipal.MousePointer = vbHourglass
                FrmEntradaMateriais.XFT_CODALMOXARIFADO = Trim(Str(XFL_ALMOXARIFADO))
                FrmEntradaMateriais.XFT_ESTOQUEENTRADA = "1"
                FrmEntradaMateriais.Show 1
                MdiPrincipal.MousePointer = vbDefault
            End If
        Case "Consumo"
            If Not FunVerifica_Permissao("TelaConsumo", "2") Then Exit Sub
            Chave = -1
            XInserir = "I"
            MdiPrincipal.MousePointer = vbHourglass
            FrmSaidaMaterial.XFT_CODALMOXARIFADO = Trim(Str(XFL_ALMOXARIFADO))
            FrmSaidaMaterial.Show 1
            MdiPrincipal.MousePointer = vbDefault
        Case "DevConsumo"
            If Not FunVerifica_Permissao("TelaConsumo", "2") Then Exit Sub
            Chave = -1
            XInserir = "I"
            MdiPrincipal.MousePointer = vbHourglass
            FrmDevConsumo.XFT_CODALMOXARIFADO = Trim(Str(XFL_ALMOXARIFADO))
            FrmDevConsumo.Show 1
            MdiPrincipal.MousePointer = vbDefault
        Case "Transferencia"
            If Not FunVerifica_Permissao("TelaTransferencia", "1") Then Exit Sub
            XGT_ESTOQUEENTRADA = "0"
            XGT_ESTOQUESAIDA = "1"
            Chave = -1
            XInserir = "I"
            MdiPrincipal.MousePointer = vbHourglass
            FrmTransferencia.XFT_TIPOTRANSF = "T"
            FrmTransferencia.XFT_CODALMOXARIFADO = Trim(Str(XFL_ALMOXARIFADO))
            FrmTransferencia.Show 1
            MdiPrincipal.MousePointer = vbDefault
        Case "Inventario"
            If Not FunVerifica_Permissao("TelaInventario", "1") Then Exit Sub
            'verifica se existe um almoxarifado central
            If Not funAlmoxarifadoCentral Then Exit Sub
            MdiPrincipal.MousePointer = vbHourglass
            TelaInventario.Show
            MdiPrincipal.MousePointer = vbDefault
            If FunLocalizaJanelasAtivas("TelaInventario") <> -1 Then
                TelaInventario.SetFocus
            End If
        Case "RelEntMat"
            If Not FunVerifica_Permissao("FrmRelEntrAnalitico", "1") Then Exit Sub
            If XGT_ALMOXARIFADOCENTRAL = "" Then
                MsgBox "Não Existe Almoxarifado, Favor Cadastrar", vbInformation + vbOKOnly, "ATENÇÃO"
                Exit Sub
            End If
            XFormulario = "FrmRelEntrAnalitico"
            If FunLocalizaJanelasAtivas("FrmRelEntrAnalitico") <> -1 Then Unload FrmRelEntrAnalitico
            FrmRelEntrAnalitico.Show
        Case "RelSaiMat"
            If Not FunVerifica_Permissao("FrmRelSaidAnaliticoData", "1") Then Exit Sub
            If XGT_ALMOXARIFADOCENTRAL = "" Then
                MsgBox "Não Existe Almoxarifado, Favor Cadastrar", vbInformation + vbOKOnly, "ATENÇÃO"
                Exit Sub
            End If
            XFormulario = "FrmRelSaidAnaliticoData"
            If FunLocalizaJanelasAtivas("FrmRelSaidAnaliticoData") <> -1 _
                    Then Unload FrmRelSaidAnaliticoData
            FrmRelSaidAnaliticoData.Show
        Case "RelBalMat"
            If Not FunVerifica_Permissao("FrmRelBalAnalitico", "2") Then Exit Sub
            If XGT_ALMOXARIFADOCENTRAL = "" Then
                MsgBox "Não Existe Almoxarifado, Favor Cadastrar", vbInformation + vbOKOnly, "ATENÇÃO"
                Exit Sub
            End If
            XFormulario = "FrmRelBalAnalitico"
            If FunLocalizaJanelasAtivas("FrmRelBalAnalitico") <> -1 _
                  Then Unload FrmRelBalAnalitico
            FrmRelBalAnalitico.Show
        Case "RelPosFisica"
            If Not FunVerifica_Permissao("FrmRelPosContabil", "1") Then Exit Sub
            If XGT_ALMOXARIFADOCENTRAL = "" Then
                MsgBox "Não Existe Almoxarifado, Favor Cadastrar", vbInformation + vbOKOnly, "ATENÇÃO"
                Exit Sub
            End If
            MdiPrincipal.MousePointer = vbHourglass
            FrmRelPosContabil.Show vbModal
            MdiPrincipal.MousePointer = vbDefault
            If FunLocalizaJanelasAtivas("FrmRelPosContabil") <> -1 Then
                FrmRelPosContabil.SetFocus
            End If
        Case "ListMateriais"
            If Not FunVerifica_Permissao("FrmRelListagem", "1") Then Exit Sub
            If XGT_ALMOXARIFADOCENTRAL = "" Then
                MsgBox "Não Existe Almoxarifado, Favor Cadastrar", vbInformation + vbOKOnly, "ATENÇÃO"
                Exit Sub
            End If
            MdiPrincipal.MousePointer = vbHourglass
            FrmRelListagem.Show vbModal
            MdiPrincipal.MousePointer = vbDefault
            If FunLocalizaJanelasAtivas("FrmRelListagem") <> -1 Then
                FrmRelListagem.SetFocus
            End If
        Case "Impressoras"
            MnuControleImpressora_Click
        Case "Sobre"
            MdiPrincipal.MousePointer = vbHourglass
            FrmSobre.Show 1
            MdiPrincipal.MousePointer = vbDefault
        Case "Sair"
            Unload Me
    End Select
    BarraFerramentasPressionada = False
    MdiPrincipal.MousePointer = vbDefault
End Sub


Private Sub MDIForm_Activate()
    ' Carrega formulario para entrada da senha do usuário
    If func_cd_operador = 0 Then
        func_cd_operador = 9999
        MdiPrincipal.MousePointer = vbHourglass
        FrmSenha.Show 1
        MdiPrincipal.MousePointer = vbDefault
    End If
  
    'Colocado temporariamente para não exportar para contabilidade
    'Usei o simbolo SP para identificar que  está burlando a proteção
'    XGT_TIPOEXPORTACAO = "CX"
'    XGB_PQUALIFIN = False
'    XGB_PQUALICONT = False
    '-------------------------------------------------------------
End Sub
Private Sub MDIForm_Load()
    Dim Diretorio As String 'Diretório onde os sistemas QualiPro estão instalados. Ex: C:\QualiAdmFin
    Dim res As VbMsgBoxResult
        
    'Apresenta a versão do sistema ( Executavel )
    MdiPrincipal.Label1.Caption = "R " & Format(App.Major, "#0") & "." & Format(App.Revision, "00")
        
    ReDim VetorJanelas(0) As Variant
    
    'TestaProtecao
    XGT_NomeAplic = "ADMFIN"
    XGT_IdAplic = "QUALIADMFIN-NIFMDAILAUQ"
    'temporario
    pTipoCopia = "Multi"
    
    If UCase(PCliente) = "EBISA" Then
        pTipoCopia = "Multi"
        XGB_PQUALIFIN = True
        XGB_PCAPI = True
        XGB_PQUALICONT = True
    ElseIf UCase(PCliente) = "RJ" Then
        pTipoCopia = "Multi"
        XGB_PQUALIFIN = True
        XGB_PQUALIEST = True
        XGB_PCOMPRAS = True
        XGB_PCAPI = True
    ElseIf UCase(PCliente) = "APAE" Then 'A Apae solicitou que o Qualimat não se comunique com os outros sistemas.
        pTipoCopia = "Mono"
        XGB_PQUALIFIN = False
        XGB_PCOMPRAS = False
        XGB_PCAPI = False
        XGB_PQUALICONT = False
        XGB_PQUALIFATS = False
    ElseIf UCase(PCliente) = "JHSF" Then
        pTipoCopia = "Multi"
        XGB_PQUALIFIN = True
        XGB_PQUALIEST = True
        XGB_PCOMPRAS = True
    Else
        subTestaProtecao XGT_NomeAplic, XGT_IdAplic, XGT_DirPadrao
        If UCase(PCliente) = "COSTA ANDRADE" Then XGB_PQUALICONT = True
    End If
    
    XGT_NomeAplic = "QUALIEST"
    
    Diretorio = Mid(App.Path, 1, (Len(App.Path) - Len("\QualiMat")))
    
    If FunVerificaVersao = False Then
        
        res = MsgBox("Máquina desatualizada! Deseja atualizar o QualiMat nesta máquina?", VbMsgBoxStyle.vbYesNo + vbQuestion, "Aviso")
        
        'Encerra a conexão com o banco
        Conexao.Close
        ConexaoRelatorio.Close
        
        If (res = vbYes) Then
            Call Shell(Diretorio & "\Atualizador\Atualizador.exe QualiMat """, vbNormalFocus)
            End
        Else
            MsgBox "A aplicação não será executada até ser atualiazada", VbMsgBoxStyle.vbInformation, "Aviso"
            End
        End If
        
    End If
    
    'Verifica se há atualização para o Atualizador Qualipro:
    If (Dir(App.Path & "\Atualizador.ini") = "Atualizador.ini") Then
        If (Dir(Diretorio & "\Atualizador\Atualizador.ini") = "Atualizador.ini") Then
            Kill Diretorio & "\Atualizador\Atualizador.ini"
        End If
        
        'Copia o arquivo Atualizador.ini para a pasta do Atualizador
        Name App.Path & "\Atualizador.ini" As Diretorio & "\Atualizador\Atualizador.ini"
        
        'Exclui a versão antiga do atualizador
        Kill Diretorio & "\Atualizador\Atualizador.exe"
        
        'Muda a extenção do arquivo Atualizador.ini para .exe
        Name Diretorio & "\Atualizador\Atualizador.ini" As Diretorio & "\Atualizador\Atualizador.exe"
    
    ElseIf (Dir(Diretorio & "\Atualizador\Atualizador.ini") = "Atualizador.ini") Then
        Kill Diretorio & "\Atualizador\Atualizador.exe"
        Name Diretorio & "\Atualizador\Atualizador.ini" As Diretorio & "\Atualizador\Atualizador.exe"
    End If
    
    MdiPrincipal.BarraStatus.Panels(2).Text = PFantasia
End Sub
Private Sub MDIForm_QueryUnload(Cancel As Integer, UnloadMode As Integer)
    Finaliza = False
    MdiPrincipal.MousePointer = vbHourglass
    FrmFinalizar.Show 1
    MdiPrincipal.MousePointer = vbDefault
    Cancel = Finaliza
End Sub
Private Sub MDIForm_Unload(Cancel As Integer)
    MnuFinalizar_Click
    Cancel = True
End Sub

Private Sub MnuAtiva_Click()
    FrmMultiEmpresa.Show 1
End Sub

Private Sub MnuAtualizar_Click()
    Conexao.Close
    ConexaoRelatorio.Close
    
    Call Shell(Mid(App.Path, 1, (Len(App.Path) - Len("\QualiMat"))) & "\Atualizador\Atualizador.exe QualiMat """, vbNormalFocus)
    End
End Sub

Private Sub MnuConBanco_Click()
   
   FrmConfBanco.Show vbModal
   
End Sub

Private Sub MnuContas_Click()
    If Not FunVerifica_Permissao("TelaPlanoContas", "1") Then
        Exit Sub
    End If
    MdiPrincipal.MousePointer = vbHourglass
    TelaPlanoContas.Show
    MdiPrincipal.MousePointer = vbDefault
    If FunLocalizaJanelasAtivas("TelaPlanoContas") <> -1 Then
        TelaPlanoContas.SetFocus
    End If
End Sub

Private Sub MnuControleImpressora_Click()
    ' Inicia caixa de diálogo de configuração de Impressora
    CdbImpressora.ShowPrinter
End Sub
Private Sub MnuControleSenhas_Click()
    If Not FunVerifica_Permissao("TelaOperador", "4") Then
        Exit Sub
    End If
    MdiPrincipal.MousePointer = vbHourglass
    TelaOperador.Show 1
    MdiPrincipal.MousePointer = vbDefault
End Sub
Private Sub MnuCotacoes_Click()
    If Not FunVerifica_Permissao("TelaCotacoes", "1") Then
        Exit Sub
    End If
    MdiPrincipal.MousePointer = vbHourglass
    XFormulario = "MdiPrincipal"
    TelaCotacoes.Show 1
    MdiPrincipal.MousePointer = vbDefault
End Sub
Private Sub MnuCr_Click()
    If Not FunVerifica_Permissao("TelaPcr", "1") Then
        Exit Sub
    End If
    MdiPrincipal.MousePointer = vbHourglass
    TelaPCR.Show
    MdiPrincipal.MousePointer = vbDefault
    If FunLocalizaJanelasAtivas("TelaPCR") <> -1 Then
        TelaPCR.SetFocus
    End If
End Sub

Private Sub MnuCRelBalAnalitico_Click()

    If Not FunVerifica_Permissao("FrmRelBalAnalitico", "2") Then Exit Sub
    
    'verifica se existe um almoxarifado central
    If Not funAlmoxarifadoCentral Then Exit Sub
    
    XFormulario = "FrmRelBalAnalitico"
    
    If FunLocalizaJanelasAtivas("FrmRelBalAnalitico") <> -1 _
     Then Unload FrmRelBalAnalitico
    FrmRelBalAnalitico.Tag = ""
    FrmRelBalAnalitico.Show
End Sub

Private Sub MnuCRelBalancCategoria_Click()

    If Not FunVerifica_Permissao("FrmRelBalContCategoria", "1") Then Exit Sub
    
    'verifica se existe um almoxarifado central
    If Not funAlmoxarifadoCentral Then Exit Sub
    
    XFormulario = "FrmRelBalContCategoria"
    
'    If FunLocalizaJanelasAtivas("FrmRelBalContCategoria") <> -1 _
'     Then Unload FrmRelBalContCategoria
'    FrmRelBalContCategoria.Show

End Sub


Private Sub MnuCRelBalancOperacao_Click()

    If Not FunVerifica_Permissao("FrmRelBalContOperacao", "2") Then Exit Sub
    
    'verifica se existe um almoxarifado central
    If Not funAlmoxarifadoCentral Then Exit Sub
    
    XFormulario = "FrmRelBalContOperacao"
    
'    If FunLocalizaJanelasAtivas("FrmRelBalContOperacao") <> -1 _
'     Then Unload FrmRelBalContOperacao
'    FrmRelBalContOperacao.Show
End Sub


Private Sub MnuCRelBalancetes_Click()
 'If Not FunVerifica_Permissao("FrmRelBalContabil", "1") Then Exit Sub
    
    'verifica se existe um almoxarifado central
    'If Not funAlmoxarifadoCentral Then Exit Sub
    
    XFormulario = "FrmRelBalContabil"
    
    If FunLocalizaJanelasAtivas("FrmRelBalContabil") <> -1 _
     Then Unload FrmRelBalContabil
    FrmRelBalContabil.Show
End Sub

Private Sub MnuCRelBalData_Click()
    If Not FunVerifica_Permissao("FrmRelBalData", "1") Then Exit Sub
    
    'verifica se existe um almoxarifado central
    If Not funAlmoxarifadoCentral Then Exit Sub
    
    XFormulario = "FrmRelBalData"
    
    If FunLocalizaJanelasAtivas("FrmRelBalData") <> -1 _
     Then Unload FrmRelBalData
    FrmRelBalData.Show
End Sub

Private Sub MnuCRelBalResCategoria_Click()
    If Not FunVerifica_Permissao("FrmRelBalResCategoria", "4") Then Exit Sub
    
    'verifica se existe um almoxarifado central
    If Not funAlmoxarifadoCentral Then Exit Sub
    
    XFormulario = "FrmRelBalResCategoria"
    
    If FunLocalizaJanelasAtivas("FrmRelBalResCategoria") <> -1 _
     Then Unload FrmRelBalResCategoria
    FrmRelBalResCategoria.Show
End Sub

Private Sub MnuCRelBalResPeriodo_Click()
    If Not FunVerifica_Permissao("FrmRelBalResPeriodo", "3") Then Exit Sub
    
    'verifica se existe um almoxarifado central
    If Not funAlmoxarifadoCentral Then Exit Sub
    
    XFormulario = "TelaRelBalResPeriodo"
    
'    If FunLocalizaJanelasAtivas("FrmRelBalResPeriodo") <> -1 _
'     Then Unload FrmRelBalResPeriodo
'
'    FrmRelBalResPeriodo.Show

    If FunLocalizaJanelasAtivas("TelaRelBalResPeriodo") = -1 Then
        MdiPrincipal.MousePointer = vbHourglass
        Set TelaRelBalResPeriodo = New FrmRelBalAnalitico
        TelaRelBalResPeriodo.Tag = "R"
        TelaRelBalResPeriodo.Show
        MdiPrincipal.MousePointer = vbDefault
    Else
        TelaRelBalResPeriodo.SetFocus
    End If
End Sub


Private Sub MnuCRelConsFaturar_Click()
    If Not FunVerifica_Permissao("FrmRelConsFaturar", "1") Then Exit Sub
    
    'verifica se existe um almoxarifado central
    If Not funAlmoxarifadoCentral Then Exit Sub
    
    XFormulario = "FrmRelConsFaturar"
    
    If FunLocalizaJanelasAtivas("FrmRelConsFaturar") <> -1 _
     Then Unload FrmRelConsFaturar
    FrmRelConsFaturar.Show
End Sub

Private Sub MnuCRelEntrAnalitico_Click()
    If Not FunVerifica_Permissao("FrmRelEntrAnalitico", "1") Then Exit Sub
    
    'verifica se existe um almoxarifado central
    If Not funAlmoxarifadoCentral Then Exit Sub
    
    XFormulario = "FrmRelEntrAnalitico"
    
    If FunLocalizaJanelasAtivas("FrmRelEntrAnalitico") <> -1 Then Unload FrmRelEntrAnalitico
    FrmRelEntrAnalitico.Show
    
End Sub

Private Sub MnuCRelEntrCategoria_Click()
    If Not FunVerifica_Permissao("FrmRelEntrResumoCat", "4") Then Exit Sub
    
    'verifica se existe um almoxarifado central
    If Not funAlmoxarifadoCentral Then Exit Sub
    
    XFormulario = "FrmRelEntrResumoCat"
    
    If FunLocalizaJanelasAtivas("FrmRelEntrResumoCat") <> -1 Then _
     Unload FrmRelEntrResumoCat
    FrmRelEntrResumoCat.Show
End Sub

Private Sub MnuCRelEntrContabil_Click()
    If Not FunVerifica_Permissao("FrmRelEntrContabil", "2") Then Exit Sub
    
    'verifica se existe um almoxarifado central
    If Not funAlmoxarifadoCentral Then Exit Sub
    
    XFormulario = "FrmRelEntrContabil"
    
    If FunLocalizaJanelasAtivas("FrmRelEntrContabil") <> -1 Then _
     Unload FrmRelEntrContabil
    FrmRelEntrContabil.Show
End Sub


Private Sub MnuCRelEntrResumo_Click()
    If Not FunVerifica_Permissao("FrmRelEntrResumoPer", "3") Then Exit Sub
    
    'verifica se existe um almoxarifado central
    If Not funAlmoxarifadoCentral Then Exit Sub
    
    XFormulario = "FrmRelEntrResumoPer"
    
    If FunLocalizaJanelasAtivas("FrmRelEntrResumoPer") <> -1 Then _
     Unload FrmRelEntrResumoPer
    FrmRelEntrResumoPer.Show
End Sub


Private Sub MnuCRelEstConsumoAnual_Click()
    If Not FunVerifica_Permissao("FrmRelEstConsumo", "1") Then Exit Sub
    
    'verifica se existe um almoxarifado central
    If Not funAlmoxarifadoCentral Then Exit Sub
    
    XFormulario = "FrmRelEstConsumo"
    
    If FunLocalizaJanelasAtivas("FrmRelEstConsumo") <> -1 _
     Then Unload FrmRelEstConsumo
    FrmRelEstConsumo.Show
End Sub

Private Sub MnuCRelEstRotatividade_Click()
    If Not FunVerifica_Permissao("FrmRelEstRotatividade", "2") Then Exit Sub
    
    'verifica se existe um almoxarifado central
    If Not funAlmoxarifadoCentral Then Exit Sub
    
    XFormulario = "FrmRelEstRotatividade"
    
    If FunLocalizaJanelasAtivas("FrmRelEstRotatividade") <> -1 _
     Then Unload FrmRelEstRotatividade
    FrmRelEstRotatividade.Show
End Sub

Private Sub MnuCRelFormRM_Click()
  If Not FunVerifica_Permissao("FrmRelListagem", "1") Then Exit Sub
  TelaRMs.SubImprimirFrmRM_Vazio
End Sub

Private Sub MnuCRelInvDivergencias_Click()
    If Not FunVerifica_Permissao("FrmRelInvDivergencia", "2") Then Exit Sub
    
    'verifica se existe um almoxarifado central
    If Not funAlmoxarifadoCentral Then Exit Sub
    
    XFormulario = "FrmRelInvDivergencia"
    
    If FunLocalizaJanelasAtivas("FrmRelInvDivergencia") <> -1 _
     Then Unload FrmRelInvDivergencia
    FrmRelInvDivergencia.Show
End Sub

Private Sub MnuCRelInvFormulario_Click()
    If Not FunVerifica_Permissao("FrmRelInvForm", "1") Then Exit Sub
    
    'verifica se existe um almoxarifado central
    If Not funAlmoxarifadoCentral Then Exit Sub
    
    XFormulario = "FrmRelInvForm"
    
    If FunLocalizaJanelasAtivas("FrmRelInvForm") <> -1 _
     Then Unload FrmRelInvForm
    FrmRelInvForm.Show
End Sub

Private Sub MnuCRelListagem_Click()
    If Not FunVerifica_Permissao("FrmRelListagem", "1") Then Exit Sub
    
    'verifica se existe um almoxarifado central
    If Not funAlmoxarifadoCentral Then Exit Sub
    
    XFormulario = "FrmRelListagem"
    
    If FunLocalizaJanelasAtivas("FrmRelListagem") <> -1 _
     Then Unload FrmRelListagem
    FrmRelListagem.Show
End Sub

Private Sub MnuCRelNotasFiscais_Click()
    If Not FunVerifica_Permissao("FrmRelEntrNotasFiscais", "1") Then Exit Sub
    
    'verifica se existe um almoxarifado central
    If Not funAlmoxarifadoCentral Then Exit Sub
    
    XFormulario = "FrmRelEntrNotasFiscais"
    
    If FunLocalizaJanelasAtivas("FrmRelEntrNotasFiscais") <> -1 Then _
     Unload FrmRelEntrNotasFiscais
    FrmRelEntrNotasFiscais.Show
End Sub

Private Sub MnuCRelPontRessu_Click()
    If Not FunVerifica_Permissao("FrmRelPontRessu", "1") Then Exit Sub
    
    'verifica se existe um almoxarifado central
    If Not funAlmoxarifadoCentral Then Exit Sub
    
    XFormulario = "FrmRelPontRessu"
    
    If FunLocalizaJanelasAtivas("FrmRelPontRessu") <> -1 _
     Then Unload FrmRelPontRessu
    FrmRelPontRessu.Show
End Sub

Private Sub MnuCRelPosContabil_Click()
    If Not FunVerifica_Permissao("FrmRelPosContabil", "1") Then Exit Sub
    
    'verifica se existe um almoxarifado central
    If Not funAlmoxarifadoCentral Then Exit Sub
    
    XFormulario = "FrmRelPosContabil"
    
    If FunLocalizaJanelasAtivas("FrmRelPosContabil") <> -1 _
     Then Unload FrmRelPosContabil
    FrmRelPosContabil.Show
End Sub

Private Sub MnuCRelSaidAnaliticoCC_Click()
    If Not FunVerifica_Permissao("FrmRelSaidAnaliticoCC", "2") Then Exit Sub
    
    'verifica se existe um almoxarifado central
    If Not funAlmoxarifadoCentral Then Exit Sub
    
    XFormulario = "TelaRelSaidAnaliticoCC"
    
    If FunLocalizaJanelasAtivas("FrmRelSaidAnaliticoCC") = -1 Then
        MdiPrincipal.MousePointer = vbHourglass
        Set TelaRelSaidAnaliticoCC = New FrmRelSaidAnaliticoData
        TelaRelSaidAnaliticoCC.LblCAT.Caption = "A"
        TelaRelSaidAnaliticoCC.LblTipo.Caption = "CC"
        TelaRelSaidAnaliticoCC.Caption = "Relatório de Saída de Materiais - Analítico Por Centro de Custo"
        TelaRelSaidAnaliticoCC.Show
        MdiPrincipal.MousePointer = vbDefault
    Else
        TelaRelSaidAnaliticoCC.SetFocus
    End If
End Sub

Private Sub MnuCRelSaidAnaliticoData_Click()
    If Not FunVerifica_Permissao("FrmRelSaidAnaliticoData", "1") Then Exit Sub
    
    'verifica se existe um almoxarifado central
    If Not funAlmoxarifadoCentral Then Exit Sub
    
    XFormulario = "TelaRelSaidAnaliticoData"
    
    If FunLocalizaJanelasAtivas("TelaRelSaidAnaliticoData") = -1 Then
        MdiPrincipal.MousePointer = vbHourglass
        Set TelaRelSaidAnaliticoData = New FrmRelSaidAnaliticoData
        TelaRelSaidAnaliticoData.LblCAT.Caption = "A"
        TelaRelSaidAnaliticoData.LblTipo.Caption = "P"
        TelaRelSaidAnaliticoData.Caption = "Relatório de Saída de Materiais - Analítico Por Período"
        TelaRelSaidAnaliticoData.Show
        MdiPrincipal.MousePointer = vbDefault
    Else
        TelaRelSaidAnaliticoData.SetFocus
    End If
End Sub

Private Sub MnuCRelSaidResumoCat_Click()
    If Not FunVerifica_Permissao("FrmRelSaidResumoCat", "5") Then Exit Sub
    
    'verifica se existe um almoxarifado central
    If Not funAlmoxarifadoCentral Then Exit Sub
    
'    XFormulario = "FrmRelSaidResumoCat"
'
'    If FunLocalizaJanelasAtivas("FrmRelSaidResumoCat") <> -1 _
'     Then Unload FrmRelSaidResumoCat
'    FrmRelSaidResumoCat.Show
    
    XFormulario = "TelaRelSaidSinteticoCAT"
    
    If FunLocalizaJanelasAtivas("TelaRelSaidSinteticoCC") = -1 Then
        MdiPrincipal.MousePointer = vbHourglass
        Set TelaRelSaidSinteticoCAT = New FrmRelSaidAnaliticoData
        TelaRelSaidSinteticoCAT.LblCAT.Caption = "S"
        TelaRelSaidSinteticoCAT.LblTipo.Caption = "SCAT"
        TelaRelSaidSinteticoCAT.Caption = "Relatório de Saída de Materiais - Sintético Por Categoria"
        TelaRelSaidSinteticoCAT.Show
        MdiPrincipal.MousePointer = vbDefault
    Else
        TelaRelSaidSinteticoCAT.SetFocus
    End If
End Sub

Private Sub MnuCRelSaidResumoCC_Click()

    If Not FunVerifica_Permissao("FrmRelSaidResumoCC", "4") Then Exit Sub
    
    'verifica se existe um almoxarifado central
    If Not funAlmoxarifadoCentral Then Exit Sub
    
    XFormulario = "TelaRelSaidSinteticoCC"
    
    If FunLocalizaJanelasAtivas("TelaRelSaidSinteticoCC") = -1 Then
        MdiPrincipal.MousePointer = vbHourglass
        Set TelaRelSaidSinteticoCC = New FrmRelSaidAnaliticoData
        TelaRelSaidSinteticoCC.LblCAT.Caption = "S"
        TelaRelSaidSinteticoCC.LblTipo.Caption = "SCC"
        TelaRelSaidSinteticoCC.Caption = "Relatório de Saída de Materiais - Sintético Por Centro de Custo"
        TelaRelSaidSinteticoCC.Show
        MdiPrincipal.MousePointer = vbDefault
    Else
        TelaRelSaidSinteticoCC.SetFocus
    End If
End Sub


Private Sub MnuCRelSaidResumoData_Click()

    If Not FunVerifica_Permissao("FrmRelSaidResumoData", "3") Then Exit Sub
    
    'verifica se existe um almoxarifado central
    If Not funAlmoxarifadoCentral Then Exit Sub
    
    XFormulario = "TelaRelSaidSinteticoData"
    
    If FunLocalizaJanelasAtivas("TelaRelSaidSinteticoData") = -1 Then
        MdiPrincipal.MousePointer = vbHourglass
        Set TelaRelSaidSinteticoData = New FrmRelSaidAnaliticoData
        TelaRelSaidSinteticoData.LblCAT.Caption = "S"
        TelaRelSaidSinteticoData.LblTipo.Caption = "SP"
        TelaRelSaidSinteticoData.Caption = "Relatório de Saída de Materiais - Sintético Por Período"
        TelaRelSaidSinteticoData.Show
        MdiPrincipal.MousePointer = vbDefault
    Else
        TelaRelSaidSinteticoData.SetFocus
    End If
End Sub


Private Sub MnuFinalizar_Click()
    Unload Me
End Sub

Private Sub MnuFornecedores_Click()
    If Not FunVerifica_Permissao("TelaFornecedores", "1") Then Exit Sub
     
    FornClie = "F"
    Pessoa = "3"
    MdiPrincipal.MousePointer = vbHourglass
    TelaFornecedores.Show
    MdiPrincipal.MousePointer = vbDefault
    If FunLocalizaJanelasAtivas("TelaFornecedores") <> -1 Then
        TelaFornecedores.SetFocus
    End If
End Sub

Private Sub MnuItensNF_Click()
    FrmRelPedidos.Show
    If FunLocalizaJanelasAtivas("FrmRelPedidos") <> -1 Then
        FrmRelPedidos.SetFocus
    End If
End Sub

Private Sub mnuManTabIndexadores_Click()
    If Not FunVerifica_Permissao("TelaMoedas", "1") Then
        Exit Sub
    End If
    MdiPrincipal.MousePointer = vbHourglass
    TelaMoedas.Show
    MdiPrincipal.MousePointer = vbDefault
    If FunLocalizaJanelasAtivas("TelaMoedas") <> -1 Then
        TelaMoedas.SetFocus
    End If
End Sub
Private Sub mnuManTabCategoria_Click()
    If Not FunVerifica_Permissao("TelaCategorias", "1") Then
        Exit Sub
    End If
    MdiPrincipal.MousePointer = vbHourglass
    TelaCategorias.Show
    MdiPrincipal.MousePointer = vbDefault
    If FunLocalizaJanelasAtivas("TelaCategorias") <> -1 Then
        TelaCategorias.SetFocus
    End If
End Sub
Private Sub mnuManTabClasseABC_Click()
    If Not FunVerifica_Permissao("TelaClasseABC", "1") Then
        Exit Sub
    End If
    MdiPrincipal.MousePointer = vbHourglass
    TelaClasseABC.Show
    MdiPrincipal.MousePointer = vbDefault
    If FunLocalizaJanelasAtivas("TelaClasseABC") <> -1 Then
        TelaClasseABC.SetFocus
    End If
End Sub
Private Sub mnuManTabFabricantes_Click()
    If Not FunVerifica_Permissao("TelaFabricantes", "1") Then
        Exit Sub
    End If
    MdiPrincipal.MousePointer = vbHourglass
    TelaFabricantes.Show
    MdiPrincipal.MousePointer = vbDefault
    If FunLocalizaJanelasAtivas("TelaFabricantes") <> -1 Then
        TelaFabricantes.SetFocus
    End If
End Sub
Private Sub mnuManTabMaterias_Click()
    'Dim XLO_ALMOXARIFADO
    'verifica permissão do usuario
    If Not FunVerifica_Permissao("TelaMateriais", "1") Then
        Exit Sub
    End If
    If Not funAlmoxarifadoCentral Then Exit Sub
    MdiPrincipal.MousePointer = vbHourglass
    TelaMateriais.Show
    MdiPrincipal.MousePointer = vbDefault
    If FunLocalizaJanelasAtivas("TelaMateriais") <> -1 Then
        TelaMateriais.SetFocus
    End If
End Sub
Private Sub mnuManTabNaturezaOperacao_Click()
    If Not FunVerifica_Permissao("TelaNaturezaOperacao", "1") Then
        Exit Sub
    End If
    MdiPrincipal.MousePointer = vbHourglass
    TelaNaturezaOperacao.Show
    MdiPrincipal.MousePointer = vbDefault
    If FunLocalizaJanelasAtivas("TelaNaturezaOperacao") <> -1 Then
        TelaNaturezaOperacao.SetFocus
    End If
End Sub


Private Sub MnuMatOrc_Click()
    'verifica permissão do usuario
'    If Not FunVerifica_Permissao("TelaMateriais", "1") Then
'        Exit Sub
'    End If
'    If Not funAlmoxarifadoCentral Then Exit Sub
    MdiPrincipal.MousePointer = vbHourglass
    TelaMatOrcados.Show
    MdiPrincipal.MousePointer = vbDefault
    If FunLocalizaJanelasAtivas("TelaMatOrcados") <> -1 Then
        TelaMatOrcados.SetFocus
    End If
End Sub

Private Sub mnuMoviEntrCompra_Click()
    If Not FunVerifica_Permissao("TelaEntradaCompra", "1") Then Exit Sub
    
    'verifica se existe um almoxarifado central
    If Not funAlmoxarifadoCentral Then Exit Sub
'    XGT_ESTOQUEENTRADA = "1"
'    TelaEntradaMateriais.Show
'    If FunLocalizaJanelasAtivas("TelaEntradaMateriais") <> -1 Then
'        TelaEntradaMateriais.SetFocus
'    End If
    If FunLocalizaJanelasAtivas("TelaCompra") = -1 Then
        MdiPrincipal.MousePointer = vbHourglass
        Set TelaCompra = New TelaEntradaMateriais
        TelaCompra.XFT_ESTOQUEENTRADA = "1"
        TelaCompra.Show
        MdiPrincipal.MousePointer = vbDefault
    Else
        TelaCompra.SetFocus
    End If
End Sub

Private Sub mnuMoviEntrConsFaturamento_Click()
    If Not FunVerifica_Permissao("TelaEntradaFatConsignacao", "4") Then
        Exit Sub
    End If
    'verifica se existe um almoxarifado central
    If Not funAlmoxarifadoCentral Then Exit Sub
'    XGT_ESTOQUEENTRADA = "7"
'    MdiPrincipal.MousePointer = vbHourglass
'    TelaEntradaMateriais.Show
'    MdiPrincipal.MousePointer = vbDefault
'    If FunLocalizaJanelasAtivas("TelaEntradaMateriais") <> -1 Then
'        TelaEntradaMateriais.SetFocus
'    End If
    If FunLocalizaJanelasAtivas("TelaFatura") = -1 Then
        MdiPrincipal.MousePointer = vbHourglass
        Set TelaFatura = New TelaEntradaMateriais
        TelaFatura.XFT_ESTOQUEENTRADA = "7"
        TelaFatura.Show
        MdiPrincipal.MousePointer = vbDefault
    Else
        TelaFatura.SetFocus
    End If
End Sub


Private Sub mnuMoviEntrConsignacao_Click()
    If Not FunVerifica_Permissao("TelaEntradaConsignacao", "1") Then
        Exit Sub
    End If
    'verifica se existe um almoxarifado central
    If Not funAlmoxarifadoCentral Then Exit Sub
'    XGT_ESTOQUEENTRADA = "3"
'    MdiPrincipal.MousePointer = vbHourglass
'    TelaEntradaMateriais.Show
'    MdiPrincipal.MousePointer = vbDefault
'    If FunLocalizaJanelasAtivas("TelaEntradaMateriais") <> -1 Then
'        TelaEntradaMateriais.SetFocus
'    End If
    If FunLocalizaJanelasAtivas("TelaRemessa") = -1 Then
        MdiPrincipal.MousePointer = vbHourglass
        Set TelaRemessa = New TelaEntradaMateriais
        TelaRemessa.XFT_ESTOQUEENTRADA = "3"
        TelaRemessa.Show
        MdiPrincipal.MousePointer = vbDefault
    Else
        TelaRemessa.SetFocus
    End If

End Sub


Private Sub mnuMoviEntrDoacao_Click()
    If Not FunVerifica_Permissao("TelaEntradaDoacao", "1") Then Exit Sub
    
    'verifica se existe um almoxarifado central
    If Not funAlmoxarifadoCentral Then Exit Sub
'    XGT_ESTOQUEENTRADA = "2"
'    TelaEntradaMateriais.Show
'    If FunLocalizaJanelasAtivas("TelaEntradaMateriais") <> -1 Then
'        TelaEntradaMateriais.SetFocus
'    End If
    If FunLocalizaJanelasAtivas("TelaDoacao") = -1 Then
        MdiPrincipal.MousePointer = vbHourglass
        Set TelaDoacao = New TelaEntradaMateriais
        TelaDoacao.XFT_ESTOQUEENTRADA = "2"
        TelaDoacao.Show
        MdiPrincipal.MousePointer = vbDefault
    Else
        TelaDoacao.SetFocus
    End If
End Sub

Private Sub mnuMovInvAjuEnt_Click()
    If Not FunVerifica_Permissao("TelaInvEntradaSaida", "1") Then
        Exit Sub
    End If
    'verifica se existe um almoxarifado central
    If Not funAlmoxarifadoCentral Then Exit Sub
'    XGT_ESTOQUEENTRADA = "0"
'    XGT_ESTOQUESAIDA = ""
'    MdiPrincipal.MousePointer = vbHourglass
'    TelaInvEntradaSaida.Show
'    MdiPrincipal.MousePointer = vbDefault
'    If FunLocalizaJanelasAtivas("TelaInvEntradaSaida") <> -1 Then
'        TelaInvEntradaSaida.SetFocus
'    End If
    If FunLocalizaJanelasAtivas("TelaInvEntra") = -1 Then
        MdiPrincipal.MousePointer = vbHourglass
        Set TelaInvEntra = New TelaInvEntradaSaida
        TelaInvEntra.XFT_ESTOQUEENTRADA = "0"
        TelaInvEntra.XFT_ESTOQUESAIDA = ""
        TelaInvEntra.Show
        MdiPrincipal.MousePointer = vbDefault
    Else
        TelaInvEntra.SetFocus
    End If
End Sub

Private Sub mnuMovInvAjuSai_Click()
    If Not FunVerifica_Permissao("TelaInvEntradaSaida", "2") Then
        Exit Sub
    End If
    'verifica se existe um almoxarifado central
    If Not funAlmoxarifadoCentral Then Exit Sub
'    XGT_ESTOQUEENTRADA = ""
'    XGT_ESTOQUESAIDA = "0"
'    MdiPrincipal.MousePointer = vbHourglass
'    TelaInvSaidadaSaida.Show
'    MdiPrincipal.MousePointer = vbDefault
'    If FunLocalizaJanelasAtivas("TelaInvSaidadaSaida") <> -1 Then
'        TelaInvSaidadaSaida.SetFocus
'    End If
    If FunLocalizaJanelasAtivas("TelaInvSaida") = -1 Then
        MdiPrincipal.MousePointer = vbHourglass
        Set TelaInvsaida = New TelaInvEntradaSaida
        TelaInvsaida.XFT_ESTOQUEENTRADA = ""
        TelaInvsaida.XFT_ESTOQUESAIDA = "0"
        TelaInvsaida.Show
        MdiPrincipal.MousePointer = vbDefault
    Else
        TelaInvsaida.SetFocus
    End If
End Sub


Private Sub mnuMovInvLevantFisico_Click()
    If Not FunVerifica_Permissao("TelaInventario", "1") Then
        Exit Sub
    End If
    'verifica se existe um almoxarifado central
    If Not funAlmoxarifadoCentral Then Exit Sub
    MdiPrincipal.MousePointer = vbHourglass
    TelaInventario.Show
    MdiPrincipal.MousePointer = vbDefault
    If FunLocalizaJanelasAtivas("TelaInventario") <> -1 Then
        TelaInventario.SetFocus
    End If
End Sub

Private Sub mnuMovSaiAplicação_Click()
    If Not FunVerifica_Permissao("TelaConsumo", "1") Then Exit Sub
    'verifica se existe um almoxarifado central
    If Not funAlmoxarifadoCentral Then Exit Sub
    XGT_ESTOQUEENTRADA = "4"
    MdiPrincipal.MousePointer = vbHourglass
    TelaConsumo.Show
    MdiPrincipal.MousePointer = vbDefault
    If FunLocalizaJanelasAtivas("TelaConsumo") <> -1 Then
        TelaConsumo.SetFocus
    End If
End Sub
Private Sub mnuMovSaidevForn_Click()
    If Not FunVerifica_Permissao("TelaSaidaFornecedor", "1") Then
        Exit Sub
    End If
    'verifica se existe um almoxarifado central
    If Not funAlmoxarifadoCentral Then Exit Sub
    XGT_ESTOQUESAIDA = "2"
    MdiPrincipal.MousePointer = vbHourglass
    TelaSaidaFornecedor.Show
    MdiPrincipal.MousePointer = vbDefault
    If FunLocalizaJanelasAtivas("TelaSaidaFornecedor") <> -1 Then
        TelaSaidaFornecedor.SetFocus
    End If
End Sub


Private Sub MnuPadEmpresa_Click()
    MdiPrincipal.MousePointer = vbHourglass
    If pTipoCopia = "Mono" Then
        XInserir = "A"
        MdiPrincipal.MousePointer = vbHourglass
        FrmPadraoEmpresa.Show 1
        MdiPrincipal.MousePointer = vbDefault
    Else
        MdiPrincipal.MousePointer = vbHourglass
        TelaEmpresas.Show
        MdiPrincipal.MousePointer = vbDefault
    End If
    MdiPrincipal.MousePointer = vbDefault
End Sub

Private Sub MnuRelAnCat_Click()
    If Not FunVerifica_Permissao("FrmRelSaidResumoCat", "5") Then Exit Sub
    
    'verifica se existe um almoxarifado central
    If Not funAlmoxarifadoCentral Then Exit Sub
    
'    XFormulario = "FrmRelSaidResumoCat"
'
'    If FunLocalizaJanelasAtivas("FrmRelSaidResumoCat") <> -1 _
'     Then Unload FrmRelSaidResumoCat
'    FrmRelSaidResumoCat.Show
    
    XFormulario = "TelaRelSaidAnaliticoCAT"
    
    If FunLocalizaJanelasAtivas("TelaRelSaidAnaliticoCAT") = -1 Then
        MdiPrincipal.MousePointer = vbHourglass
        Set TelaRelSaidAnaliticoCAT = New FrmRelSaidAnaliticoData
        TelaRelSaidAnaliticoCAT.LblCAT.Caption = "A"
        TelaRelSaidAnaliticoCAT.LblTipo.Caption = "SCAT"
        TelaRelSaidAnaliticoCAT.Caption = "Relatório de Saída de Materiais - Analítico Por Categoria"
        TelaRelSaidAnaliticoCAT.Show
        MdiPrincipal.MousePointer = vbDefault
    Else
        TelaRelSaidAnaliticoCAT.SetFocus
    End If
End Sub

Private Sub MnuRelHistMat_Click()

    If Not FunVerifica_Permissao("FrmRelBalAnalitico", "2") Then Exit Sub
    
    'verifica se existe um almoxarifado central
    If Not funAlmoxarifadoCentral Then Exit Sub
    
    XFormulario = "FrmRelBalAnalitico"
    
    If FunLocalizaJanelasAtivas("FrmRelBalAnalitico") <> -1 _
     Then Unload FrmRelBalAnalitico
    FrmRelBalAnalitico.Tag = "H"
    FrmRelBalAnalitico.Caption = "Histórico de Movimento de Materiais"
    FrmRelBalAnalitico.Show
End Sub

Private Sub MnuRM_Click()
    If Not FunVerifica_Permissao("TelaRMs", "1") Then Exit Sub
    'verifica se existe um almoxarifado central
    If Not funAlmoxarifadoCentral Then Exit Sub
    MdiPrincipal.MousePointer = vbHourglass
    TelaRMs.Show
    MdiPrincipal.MousePointer = vbDefault
    If FunLocalizaJanelasAtivas("TelaRMs") <> -1 Then
        TelaRMs.SetFocus
    End If

End Sub

Private Sub MnuSobre_Click()
    MdiPrincipal.MousePointer = vbHourglass
    FrmSobre.Show 1
    MdiPrincipal.MousePointer = vbDefault
End Sub
Private Sub mnuManTabTipoDocumentos_Click()
    If Not FunVerifica_Permissao("TelaTipoDocumento", "1") Then
        Exit Sub
    End If
    MdiPrincipal.MousePointer = vbHourglass
    TelaTipoDocumento.Show
    MdiPrincipal.MousePointer = vbDefault
    If FunLocalizaJanelasAtivas("TelaTipoDocumento") <> -1 Then
        TelaTipoDocumento.SetFocus
    End If
End Sub
Private Function funAlmoxarifadoCentral() As Boolean
    Dim XLO_ALMOXARIFADO As Object
    'Verifica se existe um CR de almoxarifado Central
    XGT_SQL = "SELECT COUNT(*) AS NAlmoxarifado FROM CentroResultados WHERE cere_bl_AlmoxCentral='S' and empr_cd_Empresa = " & PCodEmpresa
    SubQOpenRecordset XLO_ALMOXARIFADO, XGT_SQL, Estatico
    If XLO_ALMOXARIFADO.Fields("NAlmoxarifado").Value = 0 Then
        MsgBox "Não foi encontrado nenhum Centro de Resultados como Almoxarifado Central, Favor Cadastra-lo", _
        vbExclamation + vbOKOnly, "ATENÇÃO"
        XLO_ALMOXARIFADO.Close
        funAlmoxarifadoCentral = False
    Else
        XLO_ALMOXARIFADO.Close
        funAlmoxarifadoCentral = True
    End If
End Function

Private Sub MnuTransfGeral_Click()
    If Not FunVerifica_Permissao("TelaTransferencia", "1") Then
        Exit Sub
    End If
    'verifica se existe um almoxarifado central
    If Not funAlmoxarifadoCentral Then Exit Sub
    MdiPrincipal.MousePointer = vbHourglass
    TelaTransferencia.Show
    MdiPrincipal.MousePointer = vbDefault
    If FunLocalizaJanelasAtivas("TelaTransferencia") <> -1 Then
        TelaTransferencia.SetFocus
    End If
End Sub


