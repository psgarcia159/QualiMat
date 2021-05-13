VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Begin VB.Form FrmPadrao1 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Cadastro Padrao1"
   ClientHeight    =   5370
   ClientLeft      =   1875
   ClientTop       =   2850
   ClientWidth     =   9495
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5370
   ScaleWidth      =   9495
   ShowInTaskbar   =   0   'False
   Begin Threed.SSCommand CmdGravar 
      Height          =   330
      Left            =   2617
      TabIndex        =   0
      Top             =   4980
      Width           =   1365
      _Version        =   65536
      _ExtentX        =   2408
      _ExtentY        =   582
      _StockProps     =   78
      Caption         =   "&Gravar"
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
   Begin Threed.SSCommand CmdDesistir 
      Height          =   330
      Left            =   5512
      TabIndex        =   1
      Top             =   4980
      Width           =   1365
      _Version        =   65536
      _ExtentX        =   2408
      _ExtentY        =   582
      _StockProps     =   78
      Caption         =   "&Sair"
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
Attribute VB_Name = "FrmPadrao1"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
'Dim CodigoFabricante As Long 'Armazena a chave
'Dim ResFabricante As Object
' Cancela operacao
Private Sub CmdDesistir_Click()
    Unload Me
End Sub
'Carregando Formulario
Private Sub Form_Load()
        
'    Set Formulario = FrmFabricantes
'
'    If XInserir = "I" Then
'        CodigoFabricante = Chave
'        PrepararInsercao
'        DesabHabCampos False
'    ElseIf XInserir = "A" Then
'        CodigoFabricante = Chave
'        'PanCodFornecedor.Caption = Format$(TelaFornecedores.Adodc1.Recordset.Fields("focl_cd_forncli"), "00000000")
'        FraCGCCPF.Enabled = True
'        FraDados.Enabled = True
'        PreencheCampos
'    End If
'
End Sub
' OPrepara para inclusão
Sub PrepararInsercao()
'    MskCgc.Mask = ""
'    MskCgc.Text = ""
'
'    TxtNomeFantasia.Text = ""
'    TxtRazaoSocial.Text = ""
'    TxtEndereco.Text = ""
'    TxtBairro.Text = ""
'    TxtCidade.Text = ""
'    MskEstado.Mask = ""
'    MskEstado.Text = ""
'    MskCep.Mask = ""
'    MskCep.Text = ""
'    MskCep.Mask = "##.###-###"
'    TxtEMail.Text = ""
'    MskTelefone.Mask = ""
'    MskTelefone.Text = ""
'    MskTelefone.Mask = "(####)####-####"
'    MskFax.Mask = ""
'    MskFax.Text = ""
'    MskFax.Mask = "(####)####-####"
'    TxtContato.Text = ""
    
End Sub
'Desabilita/Habilita os campos em caso de inserção
Sub DesabHabCampos(XHab As Boolean)
'    TxtNomeFantasia.Enabled = XHab
'    TxtRazaoSocial.Enabled = XHab
'    TxtEndereco.Enabled = XHab
'    TxtBairro.Enabled = XHab
'    TxtCidade.Enabled = XHab
'    MskEstado.Enabled = XHab
'    MskCep.Enabled = XHab
'    TxtEMail.Enabled = XHab
'    MskTelefone.Enabled = XHab
'    MskFax.Enabled = XHab
'    TxtContato.Enabled = XHab
'
'    LblNomeFantasia.Enabled = XHab
'    LblRazaoSocial.Enabled = XHab
'    LblEndereco.Enabled = XHab
'    LblBairro.Enabled = XHab
'    LblCidade.Enabled = XHab
'    LblEstado.Enabled = XHab
'    LblCep.Enabled = XHab
'    LblEMail.Enabled = XHab
'    LblTelefone.Enabled = XHab
'    LblFax.Enabled = XHab
'    lblContato.Enabled = XHab
'    FraDados.Enabled = XHab
'    CmdGravar.Enabled = XHab
'
End Sub
'preenche campos
Sub PreencheCampos()
'    Dim sql As String
'    Dim teste As String
'    MskCgc.PromptInclude = False
'    MskCgc.Text = Format$(TelaFabricantes.Adodc1.Recordset.Fields("fabr_nr_cgc"), "##.###.###/####-##")
'    MskCgc.PromptInclude = True
'    TxtNomeFantasia.Text = funNulo(TelaFabricantes.Adodc1.Recordset.Fields("fabr_nm_fabricante"))
'    TxtRazaoSocial.Text = funNulo(TelaFabricantes.Adodc1.Recordset.Fields("fabr_nm_RazaoSocial"))
'    TxtEndereco.Text = funNulo(TelaFabricantes.Adodc1.Recordset.Fields("fabr_tx_endereco"))
'    TxtBairro.Text = funNulo(TelaFabricantes.Adodc1.Recordset.Fields("fabr_tx_bairro"))
'    TxtCidade.Text = funNulo(TelaFabricantes.Adodc1.Recordset.Fields("fabr_tx_cidade"))
'    TxtEMail.Text = funNulo(TelaFabricantes.Adodc1.Recordset.Fields("fabr_tx_email"))
'
'    TxtContato.Text = funNulo(TelaFabricantes.Adodc1.Recordset.Fields("fabr_nm_contato"))
'    If (Not IsNull(TelaFabricantes.Adodc1.Recordset.Fields("fabr_nr_cep"))) And _
'                   TelaFabricantes.Adodc1.Recordset.Fields("fabr_nr_cep") <> "" Then
'        MskCep.Text = TelaFabricantes.Adodc1.Recordset.Fields("fabr_nr_cep")
'    End If
'
'    If (Not IsNull(TelaFabricantes.Adodc1.Recordset.Fields("fabr_tx_estado"))) And _
'                   TelaFabricantes.Adodc1.Recordset.Fields("fabr_tx_estado") <> "" Then
'        MskEstado.Text = TelaFabricantes.Adodc1.Recordset.Fields("fabr_tx_estado")
'    End If
'
'    If (Not IsNull(TelaFabricantes.Adodc1.Recordset.Fields("fabr_nr_telefone"))) And _
'                   TelaFabricantes.Adodc1.Recordset.Fields("fabr_nr_telefone") <> "" Then
'        MskTelefone.Text = TelaFabricantes.Adodc1.Recordset.Fields("fabr_nr_telefone")
'    End If
'
'    If (Not IsNull(TelaFabricantes.Adodc1.Recordset.Fields("fabr_nr_fax"))) And _
'                   TelaFabricantes.Adodc1.Recordset.Fields("fabr_nr_fax") <> "" Then
'        MskFax.Text = TelaFabricantes.Adodc1.Recordset.Fields("fabr_nr_fax")
'    End If
'
End Sub
' gravação de registro
Private Sub CmdGravar_Click()
'    Dim sql As String
'
'    On Error GoTo TrataErro
'
'    If ChecarCampos Then Exit Sub
'
'    Conexao.BeginTrans
'
'    If XInserir = "I" Then
'        'Abre o banco de Dados
'        subQOpenRecordset ResFabricante, "SELECT * FROM fabricantes WHERE fabr_cd_codigo= -1", Dinamico
'        ResFabricante.AddNew
'        'Os campos que só serão gravados uma vez podem ser colocados aqui
'    Else    'Alteração
'        subQOpenRecordset ResFabricante, "SELECT * FROM fabricantes WHERE fabr_cd_codigo = " & CodigoFabricante, Dinamico
'    End If
'    ResFabricante!fabr_nr_cgc = funNulo(MskCgc.Text)
'    ResFabricante!fabr_nm_fabricante = funNulo(TxtNomeFantasia.Text)
'    ResFabricante!fabr_nm_RazaoSocial = funNulo(TxtRazaoSocial.Text)
'    ResFabricante!fabr_tx_endereco = funNulo(TxtEndereco.Text)
'    ResFabricante!fabr_tx_bairro = funNulo(TxtBairro.Text)
'    ResFabricante!fabr_tx_cidade = funNulo(TxtCidade.Text)
'    ResFabricante!fabr_tx_EMail = funNulo(TxtEMail.Text)
'    ResFabricante!fabr_tx_estado = funNulo(MskEstado.Text)
'    ResFabricante!fabr_nr_cep = funNulo(MskCep.Text)
'    ResFabricante!fabr_nr_telefone = funNulo(MskTelefone.Text)
'    ResFabricante!fabr_nr_fax = funNulo(MskFax.Text)
'    ResFabricante!fabr_nm_contato = funNulo(TxtContato.Text)
'    ResFabricante.Update
'
'    'Colocar esta condição se precisar setar o registro criado
'    'por alguma razão. Ex.: Pegar a chave quando for auto numeração
'    If XInserir = "I" Then
'        CodigoFabricante = ResFabricante!fabr_cd_codigo
'        Chave = ResFabricante!fabr_cd_codigo
'    End If
'
'    MskCgc.PromptInclude = False
'    If MskCgc.Text = "" Then
'        MskCgc.Text = Chave
'        MskCgc.PromptInclude = True
'        ResFabricante!fabr_nr_cgc = MskCgc.Text
'        ResFabricante.Update
'    End If
'    MskCgc.PromptInclude = True
'
'    ResFabricante.Close
'
'    Conexao.CommitTrans
'
'    TelaFabricantes.Adodc1.Refresh
'    Unload Formulario
'
'    Exit Sub
'
'TrataErro:
'    funTrataErros (ComMensagem)
End Sub
'quando ativa o formulario
Private Sub Form_Activate()
'    Set Formulario = FrmFabricantes
'    If MskCgc.Enabled Then
'        MskCgc.SetFocus
'    End If
End Sub
'Checagem de campos
Function ChecarCampos() As Boolean
'    ChecarCampos = True
'    If funObrigatorioTXT(TxtNomeFantasia, "O Nome é Obrigatório") Then Exit Function
'    ChecarCampos = False
End Function


