VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{DEF7CADD-83C0-11D0-A0F1-00A024703500}#7.0#0"; "TODG7.OCX"
Begin VB.Form TelaEntrTransferencia 
   Caption         =   "Manutenção e Consulta das Transferências"
   ClientHeight    =   5400
   ClientLeft      =   735
   ClientTop       =   2745
   ClientWidth     =   9330
   Icon            =   "TelaDevolucao.frx":0000
   LinkTopic       =   "Form1"
   LockControls    =   -1  'True
   MDIChild        =   -1  'True
   ScaleHeight     =   5400
   ScaleWidth      =   9330
   WindowState     =   2  'Maximized
   Begin TrueOleDBGrid70.TDBGrid TDBGrid1 
      Bindings        =   "TelaDevolucao.frx":08CA
      Height          =   4395
      Left            =   60
      TabIndex        =   0
      Top             =   60
      Width           =   9195
      _ExtentX        =   16219
      _ExtentY        =   7752
      _LayoutType     =   4
      _RowHeight      =   22
      _WasPersistedAsPixels=   0
      Columns(0)._VlistStyle=   0
      Columns(0)._MaxComboItems=   5
      Columns(0).Caption=   "Data da Transferência"
      Columns(0).DataField=   "enma_dt_Entrada"
      Columns(0)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(1)._VlistStyle=   0
      Columns(1)._MaxComboItems=   5
      Columns(1).Caption=   "Nº Documento"
      Columns(1).DataField=   "enma_nr_NotaFiscal"
      Columns(1)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(2)._VlistStyle=   0
      Columns(2)._MaxComboItems=   5
      Columns(2).Caption=   "Nº de Ordem"
      Columns(2).DataField=   "enma_nr_Ordem"
      Columns(2)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(3)._VlistStyle=   0
      Columns(3)._MaxComboItems=   5
      Columns(3).Caption=   "Nº da Requisição"
      Columns(3).DataField=   ""
      Columns(3)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(4)._VlistStyle=   0
      Columns(4)._MaxComboItems=   5
      Columns(4).Caption=   "Centro de Resultado"
      Columns(4).DataField=   "CrOrigemDescr"
      Columns(4)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns(5)._VlistStyle=   0
      Columns(5)._MaxComboItems=   5
      Columns(5).Caption=   "Valot Total"
      Columns(5).DataField=   "TotalNota"
      Columns(5).NumberFormat=   "Currency"
      Columns(5)._PropDict=   "_MaxComboItems,516,2;_VlistStyle,514,3"
      Columns.Count   =   6
      Splits(0)._UserFlags=   0
      Splits(0).ExtendRightColumn=   -1  'True
      Splits(0).MarqueeStyle=   3
      Splits(0).RecordSelectorWidth=   503
      Splits(0)._SavedRecordSelectors=   0   'False
      Splits(0).AllowColSelect=   0   'False
      Splits(0).DividerColor=   12632256
      Splits(0).SpringMode=   0   'False
      Splits(0)._PropDict=   "_ColumnProps,515,0;_UserFlags,518,3"
      Splits(0)._ColumnProps(0)=   "Columns.Count=6"
      Splits(0)._ColumnProps(1)=   "Column(0).Width=2223"
      Splits(0)._ColumnProps(2)=   "Column(0).DividerColor=0"
      Splits(0)._ColumnProps(3)=   "Column(0)._WidthInPix=2143"
      Splits(0)._ColumnProps(4)=   "Column(0)._EditAlways=0"
      Splits(0)._ColumnProps(5)=   "Column(0)._ColStyle=513"
      Splits(0)._ColumnProps(6)=   "Column(0).Order=1"
      Splits(0)._ColumnProps(7)=   "Column(0)._MinWidth=16"
      Splits(0)._ColumnProps(8)=   "Column(1).Width=1879"
      Splits(0)._ColumnProps(9)=   "Column(1).DividerColor=0"
      Splits(0)._ColumnProps(10)=   "Column(1)._WidthInPix=1799"
      Splits(0)._ColumnProps(11)=   "Column(1)._EditAlways=0"
      Splits(0)._ColumnProps(12)=   "Column(1)._ColStyle=516"
      Splits(0)._ColumnProps(13)=   "Column(1).Order=2"
      Splits(0)._ColumnProps(14)=   "Column(1)._MinWidth=77205704"
      Splits(0)._ColumnProps(15)=   "Column(2).Width=1508"
      Splits(0)._ColumnProps(16)=   "Column(2).DividerColor=0"
      Splits(0)._ColumnProps(17)=   "Column(2)._WidthInPix=1429"
      Splits(0)._ColumnProps(18)=   "Column(2)._EditAlways=0"
      Splits(0)._ColumnProps(19)=   "Column(2)._ColStyle=514"
      Splits(0)._ColumnProps(20)=   "Column(2).Order=3"
      Splits(0)._ColumnProps(21)=   "Column(2)._MinWidth=78665500"
      Splits(0)._ColumnProps(22)=   "Column(3).Width=2011"
      Splits(0)._ColumnProps(23)=   "Column(3).DividerColor=0"
      Splits(0)._ColumnProps(24)=   "Column(3)._WidthInPix=1931"
      Splits(0)._ColumnProps(25)=   "Column(3)._EditAlways=0"
      Splits(0)._ColumnProps(26)=   "Column(3)._ColStyle=516"
      Splits(0)._ColumnProps(27)=   "Column(3).Order=4"
      Splits(0)._ColumnProps(28)=   "Column(4).Width=2275"
      Splits(0)._ColumnProps(29)=   "Column(4).DividerColor=0"
      Splits(0)._ColumnProps(30)=   "Column(4)._WidthInPix=2196"
      Splits(0)._ColumnProps(31)=   "Column(4)._EditAlways=0"
      Splits(0)._ColumnProps(32)=   "Column(4)._ColStyle=516"
      Splits(0)._ColumnProps(33)=   "Column(4).Order=5"
      Splits(0)._ColumnProps(34)=   "Column(4)._MinWidth=-1"
      Splits(0)._ColumnProps(35)=   "Column(5).Width=2725"
      Splits(0)._ColumnProps(36)=   "Column(5).DividerColor=0"
      Splits(0)._ColumnProps(37)=   "Column(5)._WidthInPix=2646"
      Splits(0)._ColumnProps(38)=   "Column(5)._EditAlways=0"
      Splits(0)._ColumnProps(39)=   "Column(5)._ColStyle=514"
      Splits(0)._ColumnProps(40)=   "Column(5).Order=6"
      Splits.Count    =   1
      PrintInfos(0)._StateFlags=   0
      PrintInfos(0).Name=   "piInternal 0"
      PrintInfos(0).PageHeaderFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
      PrintInfos(0).PageFooterFont=   "Size=8.25,Charset=0,Weight=400,Underline=0,Italic=0,Strikethrough=0,Name=MS Sans Serif"
      PrintInfos(0).PageHeaderHeight=   0
      PrintInfos(0).PageFooterHeight=   0
      PrintInfos.Count=   1
      AllowUpdate     =   0   'False
      DefColWidth     =   0
      HeadLines       =   2
      FootLines       =   1
      MultipleLines   =   0
      CellTipsWidth   =   0
      DeadAreaBackColor=   12632256
      RowDividerColor =   12632256
      RowSubDividerColor=   12632256
      DirectionAfterEnter=   1
      MaxRows         =   250000
      ViewColumnCaptionWidth=   0
      ViewColumnWidth =   0
      _PropDict       =   "_ExtentX,2003,3;_ExtentY,2004,3;_LayoutType,512,2;_RowHeight,16,3;_StyleDefs,513,0;_WasPersistedAsPixels,516,2"
      _StyleDefs(0)   =   "_StyleRoot:id=0,.parent=-1,.alignment=3,.valignment=0,.bgcolor=&H80000005&"
      _StyleDefs(1)   =   ":id=0,.fgcolor=&H80000008&,.wraptext=0,.locked=0,.transparentBmp=0"
      _StyleDefs(2)   =   ":id=0,.fgpicPosition=0,.bgpicMode=0,.appearance=0,.borderSize=0,.ellipsis=0"
      _StyleDefs(3)   =   ":id=0,.borderColor=&H80000005&,.borderType=0,.bold=0,.fontsize=825,.italic=0"
      _StyleDefs(4)   =   ":id=0,.underline=0,.strikethrough=0,.charset=0"
      _StyleDefs(5)   =   ":id=0,.fontname=MS Sans Serif"
      _StyleDefs(6)   =   "Style:id=1,.parent=0,.namedParent=33"
      _StyleDefs(7)   =   "CaptionStyle:id=4,.parent=2,.namedParent=37"
      _StyleDefs(8)   =   "HeadingStyle:id=2,.parent=1,.namedParent=34,.bold=-1,.fontsize=825,.italic=0"
      _StyleDefs(9)   =   ":id=2,.underline=0,.strikethrough=0,.charset=0"
      _StyleDefs(10)  =   ":id=2,.fontname=MS Sans Serif"
      _StyleDefs(11)  =   "FooterStyle:id=3,.parent=1,.namedParent=35"
      _StyleDefs(12)  =   "InactiveStyle:id=5,.parent=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(13)  =   "SelectedStyle:id=6,.parent=1,.namedParent=36"
      _StyleDefs(14)  =   "EditorStyle:id=7,.parent=1"
      _StyleDefs(15)  =   "HighlightRowStyle:id=8,.parent=1,.namedParent=38"
      _StyleDefs(16)  =   "EvenRowStyle:id=9,.parent=1,.namedParent=39"
      _StyleDefs(17)  =   "OddRowStyle:id=10,.parent=1,.namedParent=40"
      _StyleDefs(18)  =   "RecordSelectorStyle:id=11,.parent=2,.namedParent=41"
      _StyleDefs(19)  =   "FilterBarStyle:id=12,.parent=1,.namedParent=42"
      _StyleDefs(20)  =   "Splits(0).Style:id=87,.parent=1"
      _StyleDefs(21)  =   "Splits(0).CaptionStyle:id=96,.parent=4"
      _StyleDefs(22)  =   "Splits(0).HeadingStyle:id=88,.parent=2,.alignment=2"
      _StyleDefs(23)  =   "Splits(0).FooterStyle:id=89,.parent=3"
      _StyleDefs(24)  =   "Splits(0).InactiveStyle:id=90,.parent=5"
      _StyleDefs(25)  =   "Splits(0).SelectedStyle:id=92,.parent=6,.namedParent=38"
      _StyleDefs(26)  =   "Splits(0).EditorStyle:id=91,.parent=7"
      _StyleDefs(27)  =   "Splits(0).HighlightRowStyle:id=93,.parent=8"
      _StyleDefs(28)  =   "Splits(0).EvenRowStyle:id=94,.parent=9"
      _StyleDefs(29)  =   "Splits(0).OddRowStyle:id=95,.parent=10"
      _StyleDefs(30)  =   "Splits(0).RecordSelectorStyle:id=97,.parent=11"
      _StyleDefs(31)  =   "Splits(0).FilterBarStyle:id=98,.parent=12"
      _StyleDefs(32)  =   "Splits(0).Columns(0).Style:id=102,.parent=87,.alignment=2"
      _StyleDefs(33)  =   "Splits(0).Columns(0).HeadingStyle:id=99,.parent=88"
      _StyleDefs(34)  =   "Splits(0).Columns(0).FooterStyle:id=100,.parent=89"
      _StyleDefs(35)  =   "Splits(0).Columns(0).EditorStyle:id=101,.parent=91"
      _StyleDefs(36)  =   "Splits(0).Columns(1).Style:id=16,.parent=87"
      _StyleDefs(37)  =   "Splits(0).Columns(1).HeadingStyle:id=13,.parent=88"
      _StyleDefs(38)  =   "Splits(0).Columns(1).FooterStyle:id=14,.parent=89"
      _StyleDefs(39)  =   "Splits(0).Columns(1).EditorStyle:id=15,.parent=91"
      _StyleDefs(40)  =   "Splits(0).Columns(2).Style:id=20,.parent=87,.alignment=1"
      _StyleDefs(41)  =   "Splits(0).Columns(2).HeadingStyle:id=17,.parent=88"
      _StyleDefs(42)  =   "Splits(0).Columns(2).FooterStyle:id=18,.parent=89"
      _StyleDefs(43)  =   "Splits(0).Columns(2).EditorStyle:id=19,.parent=91"
      _StyleDefs(44)  =   "Splits(0).Columns(3).Style:id=24,.parent=87"
      _StyleDefs(45)  =   "Splits(0).Columns(3).HeadingStyle:id=21,.parent=88"
      _StyleDefs(46)  =   "Splits(0).Columns(3).FooterStyle:id=22,.parent=89"
      _StyleDefs(47)  =   "Splits(0).Columns(3).EditorStyle:id=23,.parent=91"
      _StyleDefs(48)  =   "Splits(0).Columns(4).Style:id=28,.parent=87"
      _StyleDefs(49)  =   "Splits(0).Columns(4).HeadingStyle:id=25,.parent=88"
      _StyleDefs(50)  =   "Splits(0).Columns(4).FooterStyle:id=26,.parent=89"
      _StyleDefs(51)  =   "Splits(0).Columns(4).EditorStyle:id=27,.parent=91"
      _StyleDefs(52)  =   "Splits(0).Columns(5).Style:id=32,.parent=87,.alignment=1"
      _StyleDefs(53)  =   "Splits(0).Columns(5).HeadingStyle:id=29,.parent=88"
      _StyleDefs(54)  =   "Splits(0).Columns(5).FooterStyle:id=30,.parent=89"
      _StyleDefs(55)  =   "Splits(0).Columns(5).EditorStyle:id=31,.parent=91"
      _StyleDefs(56)  =   "Named:id=33:Normal"
      _StyleDefs(57)  =   ":id=33,.parent=0"
      _StyleDefs(58)  =   "Named:id=34:Heading"
      _StyleDefs(59)  =   ":id=34,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(60)  =   ":id=34,.wraptext=-1"
      _StyleDefs(61)  =   "Named:id=35:Footing"
      _StyleDefs(62)  =   ":id=35,.parent=33,.valignment=2,.bgcolor=&H8000000F&,.fgcolor=&H80000012&"
      _StyleDefs(63)  =   "Named:id=36:Selected"
      _StyleDefs(64)  =   ":id=36,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(65)  =   "Named:id=37:Caption"
      _StyleDefs(66)  =   ":id=37,.parent=34,.alignment=2"
      _StyleDefs(67)  =   "Named:id=38:HighlightRow"
      _StyleDefs(68)  =   ":id=38,.parent=33,.bgcolor=&H8000000D&,.fgcolor=&H8000000E&"
      _StyleDefs(69)  =   "Named:id=39:EvenRow"
      _StyleDefs(70)  =   ":id=39,.parent=33,.bgcolor=&HFFFF00&"
      _StyleDefs(71)  =   "Named:id=40:OddRow"
      _StyleDefs(72)  =   ":id=40,.parent=33"
      _StyleDefs(73)  =   "Named:id=41:RecordSelector"
      _StyleDefs(74)  =   ":id=41,.parent=34"
      _StyleDefs(75)  =   "Named:id=42:FilterBar"
      _StyleDefs(76)  =   ":id=42,.parent=33"
   End
   Begin Threed.SSPanel PanBotoes 
      Height          =   375
      Left            =   285
      TabIndex        =   1
      Top             =   4980
      Width           =   8760
      _Version        =   65536
      _ExtentX        =   15452
      _ExtentY        =   661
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
      BevelOuter      =   0
      Begin VB.CommandButton CmdInserir 
         Caption         =   "&Inserir"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   120
         TabIndex        =   8
         Top             =   15
         Width           =   1020
      End
      Begin VB.CommandButton CmdAlterar 
         Caption         =   "&Alterar"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   1350
         TabIndex        =   7
         Top             =   15
         Width           =   1020
      End
      Begin VB.CommandButton CmdExcluir 
         Caption         =   "&Excluir"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   2610
         TabIndex        =   6
         Top             =   15
         Width           =   1020
      End
      Begin VB.CommandButton cmdSelecao 
         Caption         =   "Se&leções"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   3855
         TabIndex        =   5
         Top             =   15
         Width           =   1020
      End
      Begin VB.CommandButton CmdOrdem 
         Caption         =   "&Ordem"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   5115
         TabIndex        =   4
         Top             =   15
         Width           =   1020
      End
      Begin VB.CommandButton Cmdimprimir 
         Caption         =   "Im&primir"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   6375
         TabIndex        =   3
         Top             =   15
         Width           =   1020
      End
      Begin VB.CommandButton CmdSair 
         Caption         =   "&Sair"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   330
         Left            =   7635
         TabIndex        =   2
         Top             =   15
         Width           =   1020
      End
   End
   Begin MSAdodcLib.Adodc Adodc1 
      Height          =   330
      Left            =   120
      Top             =   5880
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
      Caption         =   "Adodc1"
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
   Begin MSDataListLib.DataCombo cboLocalizar 
      Bindings        =   "TelaDevolucao.frx":08DF
      Height          =   315
      Left            =   2985
      TabIndex        =   9
      Top             =   4560
      Width           =   5160
      _ExtentX        =   9102
      _ExtentY        =   556
      _Version        =   393216
      Style           =   2
      ListField       =   "enma_dt_Entrada"
      BoundColumn     =   "enma_nr_Ordem"
      Text            =   ""
   End
   Begin VB.Label lblLocalizar 
      Alignment       =   1  'Right Justify
      Caption         =   "Localizar Data de Transferência:"
      ForeColor       =   &H00800000&
      Height          =   255
      Left            =   225
      TabIndex        =   10
      Top             =   4605
      Width           =   2670
   End
End
Attribute VB_Name = "TelaEntrTransferencia"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim ERRLOOP As ADODB.Error
Dim STRERROR As String
'*****************************************************************************************
'Variaveis que guardarão valores específicos de cada formulário
Dim PRIMEIRAVEZ As Boolean

Dim FRM_CONTFIL As Integer          ' Contador que armazena o número de filtros ativos
Dim FRM_ORDEM As String             ' Nome do Campo que tem a chave da Tabela ativa
Dim FRM_CAMPOS_OBRIG As String      ' Lista dos campos que são obrigatórios na tabela
Dim FRM_TIPOVAR As String           ' Tipo do campo a ser filtrado
Dim FRM_FILTROORIG As String        ' Indica os filtros determinados pelo próprio sistema
Dim FRM_FILTROATUAL As String       ' Indica o filtro atual da tabela corrente
Dim FRM_FILTRA_ESPECIAL As Integer  ' Indica se a tabela utilizada possui filtros pré-definidos pelo sistema em FiltroOrig
Dim FRM_TEM_FILTRO As Boolean       ' Informa se já foi relizado um filtro na tabela pelo usuário
Dim FRM_CONTELAORDEM As Integer     ' Indica o número de chaves utilizados para ordenação
Dim FRM_QUANTID As Long             ' Quantidade de registros da tabela
Dim FRM_FILTROU As Boolean          ' Informa se Algum campo foi filtrado
Dim FRM_ORDENS() As Integer         ' Vetor que mantem a ordem dos campos
Dim FRM_FILTROS() As String         ' Array para armazenar os Filtros da Tabela

Dim FRM_BARRAFERRAMENTASPRESSIONADA As Boolean
Dim FRM_VARIASVEZES As Boolean    'Indica se vai executar a insercao na TelaPadrao varias ou uma vez
Dim FRM_XINSERIR As String        'Flag para identificar se entrou na rotina para inserir ou alterar ('I'Inserir, 'A'Alterar, 'C'Consultar)
Dim FRM_XORIGEM As String         'Identifica a origem (que formulario) chamou o formulário ativo
Dim FRM_SQLATIVO As String        'Atualizar o SQL Ativo após modificações de filtro e ordem
'Armazena valores globais do formulario
Sub SubTelaValoresGlobais(GuardaOUPegaValores As String)
    Dim Count As Integer, Count2 As Integer
    If GuardaOUPegaValores = "G" Then 'Guardando variáveis de definição da tela
        FRM_CONTFIL = ContFil
        FRM_ORDEM = Ordem
        FRM_CAMPOS_OBRIG = Campos_Obrig
        FRM_TIPOVAR = TipoVar
        FRM_FILTROORIG = FiltroOrig
        FRM_FILTROATUAL = FiltroAtual
        FRM_FILTRA_ESPECIAL = filtra_especial
        FRM_TEM_FILTRO = Tem_Filtro
        FRM_CONTELAORDEM = ConTelaOrdem
        FRM_QUANTID = Quantid
        FRM_FILTROU = Filtrou
        FRM_BARRAFERRAMENTASPRESSIONADA = BarraFerramentasPressionada
        FRM_VARIASVEZES = VariasVezes
        FRM_XINSERIR = XInserir
        FRM_XORIGEM = XOrigem
        FRM_SQLATIVO = SQLAtivo
        xLocalCampo = Ordem
        xLocalDescricao = xLocalDescricao
        
        ReDim FRM_FILTROS(UBound(Filtros, 1), UBound(Filtros, 2))
        ReDim FRM_ORDENS(UBound(Ordens, 1)) As Integer
        
        For Count = LBound(Filtros, 1) To UBound(Filtros, 1)
            For Count2 = LBound(Filtros, 2) To UBound(Filtros, 2)
                FRM_FILTROS(Count, Count2) = Filtros(Count, Count2)
            Next Count2
        Next Count
        For Count = LBound(Ordens) To UBound(Ordens)
            FRM_ORDENS(Count) = Ordens(Count)
        Next Count
    ElseIf GuardaOUPegaValores = "P" Then  'Regravando os valores relativos a tela atual variáveis de definição da tela
        ContFil = FRM_CONTFIL
        Ordem = FRM_ORDEM
        Campos_Obrig = FRM_CAMPOS_OBRIG
        TipoVar = FRM_TIPOVAR
        FiltroOrig = FRM_FILTROORIG
        FiltroAtual = FRM_FILTROATUAL
        filtra_especial = FRM_FILTRA_ESPECIAL
        Tem_Filtro = FRM_TEM_FILTRO
        ConTelaOrdem = FRM_CONTELAORDEM
        Quantid = FRM_QUANTID
        Filtrou = FRM_FILTROU
        BarraFerramentasPressionada = FRM_BARRAFERRAMENTASPRESSIONADA
        VariasVezes = FRM_VARIASVEZES
        XInserir = FRM_XINSERIR
        XOrigem = FRM_XORIGEM
        SQLAtivo = FRM_SQLATIVO

        ReDim Filtros(UBound(FRM_FILTROS, 1), UBound(FRM_FILTROS, 2))
        ReDim Ordens(UBound(FRM_ORDENS, 1))
        
        For Count = LBound(FRM_FILTROS, 1) To UBound(FRM_FILTROS, 1)
            For Count2 = LBound(FRM_FILTROS, 2) To UBound(FRM_FILTROS, 2)
                Filtros(Count, Count2) = FRM_FILTROS(Count, Count2)
            Next Count2
        Next Count
        For Count = LBound(FRM_ORDENS) To UBound(FRM_ORDENS)
            Ordens(Count) = FRM_ORDENS(Count)
        Next Count
    End If
End Sub
Private Sub cboLocalizar_Click(Area As Integer)
    If Area = 2 Then
        Adodc1.Recordset.Bookmark = cboLocalizar.SelectedItem
    End If
End Sub
'Exclusão de regsitro
Private Sub CmdExcluir_Click()
'    Dim opcao As Integer
'    Dim Houve_Erro As Integer
'    Dim ResReg As Object        'objeto de pesquisa
'    Houve_Erro = False
'    'Verifica se moeda esta relacionada com algum Titulo - Primeira
'    subQOpenRecordset ResReg, "SELECT * FROM titulos WHERE moed_cd_moeda1 =" & Adodc1.Recordset.Fields("moed_cd_codmoeda"), Estatico
'    If Not ResReg.EOF Then
'        MsgBox "A Moeda possui movimentos cadastrados. Não é possível excluí-la.", vbCritical + vbOKOnly, "ATENÇÃO"
'        ResReg.Close
'        Exit Sub
'    End If
'    ResReg.Close
'    subDesabilitaBotoes
'    opcao = MsgBox("Confirma Remoção do Registro ?", 273, "CUIDADO")
'    If opcao = 1 Then  'Confirma exclusão
'       On Error GoTo RotuloErro
'       Conexao.BeginTrans
'       Conexao.Execute "DELETE FROM fabricantes WHERE fabr_cd_codigo =" & Adodc1.Recordset.Fields("fabr_cd_codigo")
'       Conexao.CommitTrans
'       Adodc1.Refresh
'       If Houve_Erro = False Then
'          TDBGrid1.Refresh
'          Quantid = Quantid - 1
'          MdiPrincipal.BarraStatus.Panels(3).Text = Str(Quantid) + "/" + Str(Quantid)
'          If ContFil <> 0 Then
'             subContaReg Adodc1
'          End If
'       End If
'    End If
'    subHabilitaBotoes
'    TDBGrid1.Enabled = True
'    TDBGrid1.SetFocus
'    TDBGrid1.Col = 0
'    Exit Sub
'RotuloErro:
'    Houve_Erro = True
'    funTrataErros (ComMensagem)
'    Resume Next
End Sub
'impressão da listagem
Private Sub CmdImprimir_Click()
    SubDesabilitaBotoes
    Call subImprimeListagemGRID(1, TDBGrid1.PrintInfo, "Listagem de Devoluções por CR")
    SubHabilitaBotoes
End Sub
'Fecha o formulario
Private Sub CmdSair_Click()
    MdiPrincipal.BarraStatus.Panels(3).Text = ""
    MdiPrincipal.BarraStatus.Panels(1).Text = ""
    MdiPrincipal.MousePointer = vbDefault
    Unload Me
End Sub
'Seleção de filtro
Private Sub cmdSelecao_Click()
    Dim Fil As Integer
    SubDesabilitaBotoes
    cmdSelecao.Enabled = False
    Set Formulario = TelaEntrTransferencia
    SubTelaValoresGlobais "P"
    TelaFiltro.Show 1 'Mostra a tela de filtros no modo modal
    SubTelaValoresGlobais "G"
    If Filtrou = True Then
        Fil = ContFil
        subContaReg Adodc1
        Adodc1.Refresh
        subReCarregaDados Adodc1, "", FRM_ORDEM, "", FRM_FILTROATUAL
        ContFil = Fil
    End If
    SubHabilitaBotoes
    TDBGrid1.SetFocus
End Sub
'quando ativa o formulario
Private Sub Form_Activate()
    Set Formulario = TelaEntrTransferencia
    If Not PRIMEIRAVEZ Then
        SubTelaValoresGlobais "P"
    End If
    PRIMEIRAVEZ = False
End Sub
'quando carrega o formulario
Private Sub Form_Load()
    Set Formulario = TelaEntrTransferencia
    Call subAjustaTelaLoc
    subManutencaoJanelasAtivas "I", "TelaEntrTransferencia"
    xLocalDescricao = "Data de Entrega"
    sql = "SELECT * FROM ConsESTEntradaMateriais WHERE cere_cd_PcrEntrada='" & XGL_ALMOXARIFADO & _
          "' AND enma_cd_NaturezaDocumento = '4'"
    subCarregaDados Adodc1, "", "enma_dt_Entrada", "", sql
    SubHabilitaBotoes
    filtra_especial = False
    SubTelaValoresGlobais "G"
    PRIMEIRAVEZ = True
End Sub
'quando descarrega o formulario
Private Sub Form_Unload(Cancel As Integer)
    subManutencaoJanelasAtivas "R", "TelaEntrTransferencia"
End Sub
'habilitação de botões
Private Sub SubHabilitaBotoes()
    CmdInserir.Enabled = True
    If Not funTabelaVazia(Adodc1) Then
        CmdAlterar.Enabled = True
        CmdExcluir.Enabled = True
        Cmdimprimir.Enabled = True
        CmdOrdem.Enabled = True
    Else
        CmdAlterar.Enabled = False
        CmdExcluir.Enabled = False
        Cmdimprimir.Enabled = False
        CmdOrdem.Enabled = False
    End If
    CmdSair.Enabled = True
    'Verifica se tem Filtro Ativo
    If ContFil = 0 Then
       cmdSelecao.Enabled = False
    Else
       cmdSelecao.Enabled = True
    End If
End Sub
'aciona tela de ordenação de registros
Private Sub CmdOrdem_Click()
    SubDesabilitaBotoes
    Set Formulario = TelaEntrTransferencia
    SubTelaValoresGlobais "P"
    TelaOrdem.Show 1
    SubTelaValoresGlobais "G"
    SubHabilitaBotoes
    lblLocalizar.Caption = "Localizar " & xLocalDescricao & ":"
    cboLocalizar.ListField = xLocalCampo
    cboLocalizar.Text = ""
    TDBGrid1.SetFocus
End Sub
'ativa alteração com duplo-click no grid
Private Sub TDBGrid1_DblClick()
    If Adodc1.Recordset.RecordCount <> 0 Then
        CmdAlterar_Click
    End If
End Sub
'ativa inserção de registros
Private Sub CmdInserir_Click()
    Chave = -1
    XInserir = "I"
    cboLocalizar.Text = ""
    SubDesabilitaBotoes
    FrmEntrTransferencia.Show 1
    If Chave <> -1 Then
        subReCarregaDados Adodc1, "", FRM_ORDEM, "", FRM_FILTROATUAL
        cboLocalizar.BoundText = Chave
        Adodc1.Recordset.Bookmark = cboLocalizar.SelectedItem
    End If
    SubHabilitaBotoes
End Sub
'desabilita botões
Private Sub SubDesabilitaBotoes()
    'Objetivo: Desabilita os Botões da Tela
    CmdInserir.Enabled = False
    CmdAlterar.Enabled = False
    CmdExcluir.Enabled = False
    CmdSair.Enabled = False
    Cmdimprimir.Enabled = False
    CmdOrdem.Enabled = False
End Sub
'ativa alteração de registro
Private Sub CmdAlterar_Click()
'    Chave = Adodc1.Recordset.Fields("fabr_cd_codigo")
'    XInserir = "A"
'    xChave = Adodc1.Recordset.Bookmark
'    subDesabilitaBotoes
'    FrmFabricantes.Show 1
'    subReCarregaDados Adodc1, "", FRM_Ordem, "", FRM_FiltroAtual
'    cboLocalizar.BoundText = Chave
'    If Not IsNull(cboLocalizar.SelectedItem) Then Adodc1.Recordset.Bookmark = cboLocalizar.SelectedItem
'    subHabilitaBotoes
End Sub
' ativa alteração via grid
Private Sub TDBGrid1_MouseUp(Button As Integer, Shift As Integer, x As Single, y As Single)
'     If Button = 2 And CmdInserir.Caption = "&Inserir" Then  'Verifica se o botão da direita foi pressionado
'        Set Formulario = TelaEntrTransferencia
'        subTelaValoresGlobais "P"
'        funExecutaFiltro Adodc1, Formulario, x
'        subTelaValoresGlobais "G"
'    End If
'    subHabilitaBotoes
End Sub

