VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{67397AA1-7FB1-11D0-B148-00A0C922E820}#6.0#0"; "MSADODC.OCX"
Object = "{F0D2F211-CCB0-11D0-A316-00AA00688B10}#1.0#0"; "MSDATLST.OCX"
Object = "{86CF1D34-0C5F-11D2-A9FC-0000F8754DA1}#2.0#0"; "MSCOMCT2.OCX"
Begin VB.Form FrmRelPedidos 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Itens das Notas Fiscais"
   ClientHeight    =   2370
   ClientLeft      =   45
   ClientTop       =   330
   ClientWidth     =   5835
   BeginProperty Font 
      Name            =   "Tahoma"
      Size            =   8.25
      Charset         =   0
      Weight          =   400
      Underline       =   0   'False
      Italic          =   0   'False
      Strikethrough   =   0   'False
   EndProperty
   Icon            =   "FrmRelPedidos.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   2370
   ScaleWidth      =   5835
   StartUpPosition =   1  'CenterOwner
   Begin Threed.SSPanel SSPanel1 
      Height          =   1500
      Left            =   120
      TabIndex        =   5
      Top             =   360
      Width           =   5640
      _Version        =   65536
      _ExtentX        =   9948
      _ExtentY        =   2646
      _StockProps     =   15
      BackColor       =   14215660
      BeginProperty Font {0BE35203-8F91-11CE-9DE3-00AA004BB851} 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Begin VB.TextBox TxtAF 
         Height          =   315
         Left            =   3870
         MaxLength       =   14
         TabIndex        =   9
         Top             =   180
         Width           =   1500
      End
      Begin VB.CommandButton CmdLimpaMaterial 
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
         Left            =   5055
         Picture         =   "FrmRelPedidos.frx":2AFA
         Style           =   1  'Graphical
         TabIndex        =   15
         TabStop         =   0   'False
         Top             =   990
         Width           =   315
      End
      Begin VB.CommandButton CmdLimpaFornecedor 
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
         Left            =   5055
         Picture         =   "FrmRelPedidos.frx":2BFC
         Style           =   1  'Graphical
         TabIndex        =   12
         TabStop         =   0   'False
         Top             =   585
         Width           =   315
      End
      Begin VB.TextBox TxtNF 
         Height          =   315
         Left            =   1335
         MaxLength       =   14
         TabIndex        =   7
         Top             =   180
         Width           =   1500
      End
      Begin MSDataListLib.DataCombo cboFornecedor 
         Bindings        =   "FrmRelPedidos.frx":2CFE
         Height          =   315
         Left            =   1335
         TabIndex        =   11
         Top             =   585
         Width           =   3675
         _ExtentX        =   6482
         _ExtentY        =   556
         _Version        =   393216
         ListField       =   "focl_tx_Fantasia"
         BoundColumn     =   "focl_cd_FornCli"
         Text            =   ""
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
      Begin MSDataListLib.DataCombo cboMaterial 
         Bindings        =   "FrmRelPedidos.frx":2D1A
         Height          =   315
         Left            =   1335
         TabIndex        =   14
         Top             =   990
         Width           =   3675
         _ExtentX        =   6482
         _ExtentY        =   556
         _Version        =   393216
         ListField       =   "mate_tx_nomegenerico"
         BoundColumn     =   "mate_cd_reduzido"
         Text            =   ""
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
      Begin VB.Label LblAF 
         Alignment       =   1  'Right Justify
         Caption         =   "Nº AF:"
         Height          =   195
         Left            =   2655
         TabIndex        =   8
         Top             =   225
         Width           =   1155
      End
      Begin VB.Label LblMaterial 
         Alignment       =   1  'Right Justify
         Caption         =   "Material:"
         Height          =   195
         Left            =   90
         TabIndex        =   13
         Top             =   1050
         Width           =   1200
      End
      Begin VB.Label LblFornecedor 
         Alignment       =   1  'Right Justify
         Caption         =   "Fornecedor:"
         Height          =   195
         Left            =   90
         TabIndex        =   10
         Top             =   645
         Width           =   1200
      End
      Begin VB.Label LblNF 
         Alignment       =   1  'Right Justify
         Caption         =   "Nota Fiscal:"
         Height          =   195
         Left            =   120
         TabIndex        =   6
         Top             =   225
         Width           =   1155
      End
   End
   Begin VB.Frame Frame2 
      Caption         =   "Período de Recebimento do Material:"
      BeginProperty Font 
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   700
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      Height          =   705
      Left            =   120
      TabIndex        =   0
      Top             =   0
      Visible         =   0   'False
      Width           =   5595
      Begin MSComCtl2.DTPicker dtpInicio 
         Height          =   315
         Left            =   1020
         TabIndex        =   2
         Top             =   285
         Width           =   1515
         _ExtentX        =   2672
         _ExtentY        =   556
         _Version        =   393216
         CheckBox        =   -1  'True
         Format          =   15728641
         CurrentDate     =   37520
      End
      Begin MSComCtl2.DTPicker dtpFim 
         Height          =   315
         Left            =   3540
         TabIndex        =   4
         Top             =   285
         Width           =   1515
         _ExtentX        =   2672
         _ExtentY        =   556
         _Version        =   393216
         CheckBox        =   -1  'True
         Format          =   15728641
         CurrentDate     =   37520
      End
      Begin VB.Label LblFim 
         Alignment       =   1  'Right Justify
         Caption         =   "Fim:"
         Height          =   195
         Left            =   2820
         TabIndex        =   3
         Top             =   345
         Width           =   615
      End
      Begin VB.Label LblInicio 
         Alignment       =   1  'Right Justify
         Caption         =   "Inicio:"
         Height          =   195
         Left            =   300
         TabIndex        =   1
         Top             =   345
         Width           =   615
      End
   End
   Begin VB.CommandButton cmdImprimir 
      Caption         =   "Imprimir..."
      Height          =   330
      Left            =   3165
      TabIndex        =   16
      Top             =   1950
      Width           =   1215
   End
   Begin VB.CommandButton cmdCancelar 
      Caption         =   "Cancelar"
      Height          =   330
      Left            =   4500
      TabIndex        =   17
      Top             =   1950
      Width           =   1215
   End
   Begin MSAdodcLib.Adodc datCC 
      Height          =   330
      Left            =   120
      Top             =   1890
      Visible         =   0   'False
      Width           =   1515
      _ExtentX        =   2672
      _ExtentY        =   582
      ConnectMode     =   0
      CursorLocation  =   3
      IsolationLevel  =   -1
      ConnectionTimeout=   15
      CommandTimeout  =   30
      CursorType      =   3
      LockType        =   3
      CommandType     =   1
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
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _Version        =   393216
   End
   Begin MSAdodcLib.Adodc datFornecedor 
      Height          =   330
      Left            =   120
      Top             =   2250
      Visible         =   0   'False
      Width           =   1515
      _ExtentX        =   2672
      _ExtentY        =   582
      ConnectMode     =   0
      CursorLocation  =   3
      IsolationLevel  =   -1
      ConnectionTimeout=   15
      CommandTimeout  =   30
      CursorType      =   3
      LockType        =   3
      CommandType     =   1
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
         Name            =   "Tahoma"
         Size            =   8.25
         Charset         =   0
         Weight          =   400
         Underline       =   0   'False
         Italic          =   0   'False
         Strikethrough   =   0   'False
      EndProperty
      _Version        =   393216
   End
   Begin MSAdodcLib.Adodc datMaterial 
      Height          =   330
      Left            =   120
      Top             =   3780
      Visible         =   0   'False
      Width           =   1515
      _ExtentX        =   2672
      _ExtentY        =   582
      ConnectMode     =   0
      CursorLocation  =   3
      IsolationLevel  =   -1
      ConnectionTimeout=   15
      CommandTimeout  =   30
      CursorType      =   3
      LockType        =   3
      CommandType     =   1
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
         Name            =   "Tahoma"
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
Attribute VB_Name = "FrmRelPedidos"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False



Private Sub cmdCancelar_Click()
  Unload Me
End Sub

Private Sub cmdImprimir_Click()
  Dim FiltroData As String
  Dim FiltroFornecedor As String
  Dim FiltroMaterial As String
  Dim FiltroNF As String
  Dim FiltroAF As String
  
  If TxtAF.Text = "" Then
    MsgBox "O nº da AF é obrigatório!", vbCritical, "ATENÇÃO"
    Exit Sub
  End If
  
  FiltroData = "Periodo: Geral"
  FiltroFornecedor = "Fornecedor: Geral"
  FiltroMaterial = "Material: Geral"
  FiltroNF = "Nota Fiscal: Geral"
  FiltroAF = "Nº AF: Geral"
  
  XGT_SELECAO = ""
  XGT_CONJUNCAO = ""
  
  
  'Fornecedor
  If cboFornecedor.Text <> "" Then
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
      "focl_cd_forncli = " & cboFornecedor.BoundText
    XGT_CONJUNCAO = " AND "
    FiltroFornecedor = "Fornecedor: " & cboFornecedor.Text
  End If
  
  'Material
  If cboMaterial.Text <> "" Then
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
      "mate_cd_reduzido = " & cboMaterial.BoundText
    XGT_CONJUNCAO = " AND "
    FiltroMaterial = "Material: " & cboMaterial.Text
  End If
  
  'Notas Fiscais
  If TxtNF.Text <> "" Then
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
      "enma_nr_NotaFiscal = '" & TxtNF.Text & "'"
    XGT_CONJUNCAO = " AND "
    FiltroNF = "Nota Fiscal: " & TxtNF.Text
  End If
  
  'AF
  If TxtAF.Text <> "" Then
    XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & _
      "aufo_cd_Codigo = '" & TxtAF.Text & "'"
    XGT_CONJUNCAO = " AND "
    FiltroAF = "Nº AF: " & TxtAF.Text
  End If
  
  'Empresa Ativa
  XGT_SELECAO = XGT_SELECAO & XGT_CONJUNCAO & "empr_cd_empresa = " & CStr(PCodEmpresa)

  'Prepara o recordset do relatorio
  Set XGO_RSCABECALHO = Conexao.Execute("SELECT * FROM Empresas WHERE empr_cd_empresa = " & PCodEmpresa)
  Set XGO_RSRELATORIO = Conexao.Execute("SELECT * FROM ConsCOMRelPedidos WHERE " & XGT_SELECAO)
  If XGO_RSRELATORIO.EOF Then
    MsgBox "Não existem registros a serem impressos", vbInformation, "Relatório sem dados"
    Exit Sub
  End If
  
  'Larissa, 15/01/09 - O relatório modificado para a CA foi adaptado para funcionar em todas as empresas
  Set XGR_RELATORIO = XGR_APLICACAO.OpenReport(App.Path & "\Relatorios\RelPedidos_CA.rpt")
  
  
  'Passa o recordset para o relatorio
  XGR_RELATORIO.Database.SetDataSource XGO_RSRELATORIO, 3, 1
  
  'Ativa o relatório
  With XGR_RELATORIO.FormulaFields
    .GetItemByName("Codigo").Text = PCodEmpresa
    .GetItemByName("FiltroFornecedor").Text = Chr(34) & FiltroFornecedor & Chr(34)
    .GetItemByName("FiltroMaterial").Text = Chr(34) & FiltroMaterial & Chr(34)
    .GetItemByName("FiltroNF").Text = Chr(34) & FiltroNF & Chr(34)
    .GetItemByName("FiltroAF").Text = Chr(34) & FiltroAF & Chr(34)
  End With
  FrmVisRelatorios.SubAlterarDataSource_Subrelatorios XGR_RELATORIO, XGO_RSCABECALHO, "Empresas"
  FrmVisRelatorios.SubVerRelatorio XGR_RELATORIO, ""
End Sub

Private Sub CmdLimpaFornecedor_Click()
  cboFornecedor.BoundText = ""
End Sub

Private Sub CmdLimpaMaterial_Click()
  cboMaterial.BoundText = ""
End Sub

Private Sub Form_Load()
  Set Formulario = Me
  Call subCentralizaFormulario(Formulario)
  
  dtpInicio.Value = Date - 30
  dtpFim.Value = Date
  
  subConectarControleDadosNV datFornecedor, _
    "SELECT focl_cd_FornCli, focl_tx_Fantasia " & _
    "FROM FornClientes " & _
    "WHERE focl_tx_Tipo <> 'F' ORDER BY focl_tx_Fantasia", _
    Estatico
  subConectarControleDadosNV datMaterial, _
    "SELECT mate_cd_reduzido, mate_tx_nomegenerico " & _
    "FROM Materiais ORDER BY mate_tx_nomegenerico", _
    Estatico
    
End Sub
