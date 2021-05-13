VERSION 5.00
Object = "{0BA686C6-F7D3-101A-993E-0000C0EF6F5E}#1.0#0"; "THREED32.OCX"
Object = "{C932BA88-4374-101B-A56C-00AA003668DC}#1.1#0"; "MSMASK32.OCX"
Begin VB.Form FrmFabricantes 
   BorderStyle     =   3  'Fixed Dialog
   Caption         =   "Cadastro de Fabricantes"
   ClientHeight    =   5370
   ClientLeft      =   1620
   ClientTop       =   1425
   ClientWidth     =   9435
   Icon            =   "FrmFabricantes.frx":0000
   LinkTopic       =   "Form1"
   MaxButton       =   0   'False
   MinButton       =   0   'False
   ScaleHeight     =   5370
   ScaleWidth      =   9435
   ShowInTaskbar   =   0   'False
   StartUpPosition =   1  'CenterOwner
   Begin VB.Frame FraDados 
      Height          =   4290
      Left            =   60
      TabIndex        =   16
      Top             =   600
      Width           =   9300
      Begin VB.TextBox TxtContato 
         Height          =   315
         Left            =   1520
         MaxLength       =   30
         TabIndex        =   12
         Top             =   3870
         Width           =   7635
      End
      Begin VB.TextBox TxtBairro 
         Height          =   315
         Left            =   1520
         MaxLength       =   20
         TabIndex        =   5
         Top             =   1310
         Width           =   3390
      End
      Begin VB.TextBox TxtCidade 
         Height          =   315
         Left            =   1520
         MaxLength       =   20
         TabIndex        =   6
         Top             =   1680
         Width           =   3420
      End
      Begin VB.TextBox TxtEndereco 
         Height          =   315
         Left            =   1520
         MaxLength       =   80
         TabIndex        =   4
         Top             =   930
         Width           =   7635
      End
      Begin VB.TextBox TxtEMail 
         Height          =   315
         Left            =   1520
         MaxLength       =   30
         TabIndex        =   9
         Top             =   2780
         Width           =   4230
      End
      Begin VB.TextBox TxtRazaoSocial 
         Height          =   315
         Left            =   1520
         MaxLength       =   30
         TabIndex        =   3
         Top             =   560
         Width           =   7635
      End
      Begin VB.TextBox TxtNomeFantasia 
         Height          =   315
         Left            =   1520
         MaxLength       =   30
         TabIndex        =   2
         Top             =   200
         Width           =   3900
      End
      Begin MSMask.MaskEdBox MskCep 
         Height          =   315
         Left            =   1520
         TabIndex        =   8
         Top             =   2420
         Width           =   1110
         _ExtentX        =   1958
         _ExtentY        =   556
         _Version        =   393216
         MaxLength       =   10
         Mask            =   "##.###-###"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox MskEstado 
         Height          =   315
         Left            =   1520
         TabIndex        =   7
         Top             =   2050
         Width           =   495
         _ExtentX        =   873
         _ExtentY        =   556
         _Version        =   393216
         MaxLength       =   2
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox MskFax 
         Height          =   315
         Left            =   1520
         TabIndex        =   11
         Top             =   3500
         Width           =   1740
         _ExtentX        =   3069
         _ExtentY        =   556
         _Version        =   393216
         MaxLength       =   15
         Mask            =   "(####)####-####"
         PromptChar      =   "_"
      End
      Begin MSMask.MaskEdBox MskTelefone 
         Height          =   315
         Left            =   1520
         TabIndex        =   10
         Top             =   3130
         Width           =   1740
         _ExtentX        =   3069
         _ExtentY        =   556
         _Version        =   393216
         MaxLength       =   15
         Mask            =   "(####)####-####"
         PromptChar      =   "_"
      End
      Begin VB.Label lblContato 
         Alignment       =   1  'Right Justify
         Caption         =   "Contato:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   270
         TabIndex        =   27
         Top             =   3915
         Width           =   1185
      End
      Begin VB.Label LblEMail 
         Alignment       =   1  'Right Justify
         Caption         =   "E-Mail:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   765
         TabIndex        =   26
         Top             =   2825
         Width           =   690
      End
      Begin VB.Label LblCep 
         Alignment       =   1  'Right Justify
         Caption         =   "CEP:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   990
         TabIndex        =   25
         Top             =   2465
         Width           =   465
      End
      Begin VB.Label LblTelefone 
         Alignment       =   1  'Right Justify
         Caption         =   "Telefone:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   630
         TabIndex        =   24
         Top             =   3175
         Width           =   825
      End
      Begin VB.Label LblEstado 
         Alignment       =   1  'Right Justify
         Caption         =   "Estado:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   795
         TabIndex        =   23
         Top             =   2095
         Width           =   660
      End
      Begin VB.Label LblCidade 
         Alignment       =   1  'Right Justify
         Caption         =   "Cidade:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   750
         TabIndex        =   22
         Top             =   1725
         Width           =   705
      End
      Begin VB.Label LblFax 
         Alignment       =   1  'Right Justify
         Caption         =   "Fax:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   990
         TabIndex        =   21
         Top             =   3545
         Width           =   465
      End
      Begin VB.Label LblNomeFantasia 
         Alignment       =   1  'Right Justify
         Caption         =   "Nome Fantasia:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   90
         TabIndex        =   20
         Top             =   260
         Width           =   1365
      End
      Begin VB.Label LblRazaoSocial 
         Alignment       =   1  'Right Justify
         Caption         =   "Razão Social:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Left            =   60
         TabIndex        =   19
         Top             =   612
         Width           =   1395
      End
      Begin VB.Label LblEndereco 
         Alignment       =   1  'Right Justify
         Caption         =   "Endereço:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   195
         Left            =   570
         TabIndex        =   18
         Top             =   990
         Width           =   885
      End
      Begin VB.Label LblBairro 
         Alignment       =   1  'Right Justify
         Caption         =   "Bairro:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   225
         Left            =   750
         TabIndex        =   17
         Top             =   1355
         Width           =   705
      End
   End
   Begin VB.Frame FraCGCCPF 
      Height          =   600
      Left            =   60
      TabIndex        =   0
      Top             =   0
      Width           =   4230
      Begin MSMask.MaskEdBox MskCgc 
         Height          =   315
         Left            =   1530
         TabIndex        =   1
         Top             =   180
         Width           =   2175
         _ExtentX        =   3836
         _ExtentY        =   556
         _Version        =   393216
         MaxLength       =   18
         Mask            =   "##.###.###/####-##"
         PromptChar      =   "_"
      End
      Begin VB.Label LblCGC 
         Alignment       =   1  'Right Justify
         Caption         =   "CGC/CPF:"
         BeginProperty Font 
            Name            =   "MS Sans Serif"
            Size            =   8.25
            Charset         =   0
            Weight          =   700
            Underline       =   0   'False
            Italic          =   0   'False
            Strikethrough   =   0   'False
         EndProperty
         Height          =   210
         Left            =   390
         TabIndex        =   15
         Top             =   225
         Width           =   1050
      End
   End
   Begin Threed.SSCommand CmdGravar 
      Height          =   330
      Left            =   2587
      TabIndex        =   13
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
      Left            =   5482
      TabIndex        =   14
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
Attribute VB_Name = "FrmFabricantes"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = False
Attribute VB_PredeclaredId = True
Attribute VB_Exposed = False
Option Explicit
Dim CodigoFabricante As Long 'Armazena a chave
Dim ResFabricante As Object
' Cancela operacao
Private Sub CmdDesistir_Click()
    Unload Me
End Sub
'Carregando Formulario
Private Sub Form_Load()
        
    Set Formulario = FrmFabricantes
    
    If XInserir = "I" Then
        FrmFabricantes.Caption = FrmFabricantes.Caption & " - Inclusão"
        CodigoFabricante = Chave
        subPrepararInsercao
        subDesabHabCampos False
    ElseIf XInserir = "A" Then
        FrmFabricantes.Caption = FrmFabricantes.Caption & " - Alteração"
        CodigoFabricante = Chave
        'PanCodFornecedor.Caption = Format$(TelaFornecedores.Adodc1.Recordset.Fields("focl_cd_forncli"), "00000000")
        FraCGCCPF.Enabled = True
        FraDados.Enabled = True
        subPreencheCampos
    End If
    
End Sub
' OPrepara para inclusão
Sub subPrepararInsercao()
    MskCgc.Mask = ""
    MskCgc.Text = ""
        
    TxtNomeFantasia.Text = ""
    TxtRazaoSocial.Text = ""
    TxtEndereco.Text = ""
    TxtBairro.Text = ""
    TxtCidade.Text = ""
    MskEstado.Mask = ""
    MskEstado.Text = ""
    MskCep.Mask = ""
    MskCep.Text = ""
    MskCep.Mask = "##.###-###"
    TxtEMail.Text = ""
    MskTelefone.Mask = ""
    MskTelefone.Text = ""
    MskTelefone.Mask = "(####)####-####"
    MskFax.Mask = ""
    MskFax.Text = ""
    MskFax.Mask = "(####)####-####"
    TxtContato.Text = ""
    
End Sub
'Desabilita/Habilita os campos em caso de inserção
Sub subDesabHabCampos(XHab As Boolean)
    TxtNomeFantasia.Enabled = XHab
    TxtRazaoSocial.Enabled = XHab
    TxtEndereco.Enabled = XHab
    TxtBairro.Enabled = XHab
    TxtCidade.Enabled = XHab
    MskEstado.Enabled = XHab
    MskCep.Enabled = XHab
    TxtEMail.Enabled = XHab
    MskTelefone.Enabled = XHab
    MskFax.Enabled = XHab
    TxtContato.Enabled = XHab
    
    LblNomeFantasia.Enabled = XHab
    LblRazaoSocial.Enabled = XHab
    LblEndereco.Enabled = XHab
    LblBairro.Enabled = XHab
    LblCidade.Enabled = XHab
    LblEstado.Enabled = XHab
    LblCep.Enabled = XHab
    LblEMail.Enabled = XHab
    LblTelefone.Enabled = XHab
    LblFax.Enabled = XHab
    lblContato.Enabled = XHab
    FraDados.Enabled = XHab
    CmdGravar.Enabled = XHab
    
End Sub
'quando receber o focu
Private Sub MskCep_GotFocus()
    subSelecionaMSK MskCep
End Sub
'quando recebe o focu
Private Sub MskCGC_GotFocus()
    subSelecionaMSK MskCgc
End Sub
'apos sair do campo cgc
Private Sub MskCGC_LostFocus()
    MskCgc.PromptInclude = False
    If MskCgc.Text <> "" Then
        If Val(MskCgc.Text) <> CodigoFabricante Then
            If Not FunConfereCGC(MskCgc) Then
                MsgBox "CGC Invalido!", vbInformation + vbOKOnly, "Atenção!"
                MskCgc.PromptInclude = True
                MskCgc.SetFocus
                subSelecionaMSK MskCgc
                Exit Sub
            End If
        End If
    End If
    MskCgc.PromptInclude = True
    subDesabHabCampos True
    TxtNomeFantasia.SetFocus
End Sub
'preenche campos
Sub subPreencheCampos()
    Dim sql As String
    Dim teste As String
    MskCgc.PromptInclude = False
    MskCgc.Text = Format$(TelaFabricantes.Adodc1.Recordset.Fields("fabr_nr_cgc"), "##.###.###/####-##")
    MskCgc.PromptInclude = True
    TxtNomeFantasia.Text = FunNulo(TelaFabricantes.Adodc1.Recordset.Fields("fabr_tx_fabricante"))
    TxtRazaoSocial.Text = FunNulo(TelaFabricantes.Adodc1.Recordset.Fields("fabr_tx_RazaoSocial"))
    TxtEndereco.Text = FunNulo(TelaFabricantes.Adodc1.Recordset.Fields("fabr_tx_endereco"))
    TxtBairro.Text = FunNulo(TelaFabricantes.Adodc1.Recordset.Fields("fabr_tx_bairro"))
    TxtCidade.Text = FunNulo(TelaFabricantes.Adodc1.Recordset.Fields("fabr_tx_cidade"))
    TxtEMail.Text = FunNulo(TelaFabricantes.Adodc1.Recordset.Fields("fabr_tx_email"))
    
    TxtContato.Text = FunNulo(TelaFabricantes.Adodc1.Recordset.Fields("fabr_tx_contato"))
    If (Not IsNull(TelaFabricantes.Adodc1.Recordset.Fields("fabr_nr_cep"))) And _
                   TelaFabricantes.Adodc1.Recordset.Fields("fabr_nr_cep") <> "" Then
        MskCep.Text = TelaFabricantes.Adodc1.Recordset.Fields("fabr_nr_cep")
    End If
    
    If (Not IsNull(TelaFabricantes.Adodc1.Recordset.Fields("fabr_tx_estado"))) And _
                   TelaFabricantes.Adodc1.Recordset.Fields("fabr_tx_estado") <> "" Then
        MskEstado.Text = TelaFabricantes.Adodc1.Recordset.Fields("fabr_tx_estado")
    End If
    
    If (Not IsNull(TelaFabricantes.Adodc1.Recordset.Fields("fabr_nr_telefone"))) And _
                   TelaFabricantes.Adodc1.Recordset.Fields("fabr_nr_telefone") <> "" Then
        MskTelefone.Text = TelaFabricantes.Adodc1.Recordset.Fields("fabr_nr_telefone")
    End If
    
    If (Not IsNull(TelaFabricantes.Adodc1.Recordset.Fields("fabr_nr_fax"))) And _
                   TelaFabricantes.Adodc1.Recordset.Fields("fabr_nr_fax") <> "" Then
        MskFax.Text = TelaFabricantes.Adodc1.Recordset.Fields("fabr_nr_fax")
    End If
    
End Sub
' gravação de registro
Private Sub CmdGravar_Click()
    Dim sql As String
    
    On Error GoTo TrataErro
    
    If funChecarCampos Then Exit Sub

    Conexao.BeginTrans

    If XInserir = "I" Then
        'Abre o banco de Dados
        SubQOpenRecordset ResFabricante, "SELECT * FROM fabricantes WHERE fabr_cd_codigo= -1", Dinamico
        ResFabricante.AddNew
        'Os campos que só serão gravados uma vez podem ser colocados aqui
    Else    'Alteração
        SubQOpenRecordset ResFabricante, "SELECT * FROM fabricantes WHERE fabr_cd_codigo = " & CodigoFabricante, Dinamico
    End If
    ResFabricante!fabr_nr_cgc = FunNulo(MskCgc.Text)
    ResFabricante!fabr_tx_fabricante = FunNulo(TxtNomeFantasia.Text)
    ResFabricante!fabr_tx_RazaoSocial = FunNulo(TxtRazaoSocial.Text)
    ResFabricante!fabr_tx_endereco = FunNulo(TxtEndereco.Text)
    ResFabricante!fabr_tx_bairro = FunNulo(TxtBairro.Text)
    ResFabricante!fabr_tx_cidade = FunNulo(TxtCidade.Text)
    ResFabricante!fabr_tx_EMail = FunNulo(TxtEMail.Text)
    ResFabricante!fabr_tx_estado = FunNulo(MskEstado.Text)
    ResFabricante!fabr_nr_cep = FunNulo(MskCep.Text)
    ResFabricante!fabr_nr_telefone = FunNulo(MskTelefone.Text)
    ResFabricante!fabr_nr_fax = FunNulo(MskFax.Text)
    ResFabricante!fabr_tx_contato = FunNulo(TxtContato.Text)
    ResFabricante.Update

    'Colocar esta condição se precisar setar o registro criado
    'por alguma razão. Ex.: Pegar a chave quando for auto numeração
    If XInserir = "I" Then
        CodigoFabricante = ResFabricante!fabr_cd_Codigo
        Chave = ResFabricante!fabr_cd_Codigo
    End If

    ResFabricante.Close
    Set ResFabricante = Nothing
    
    
    MskCgc.PromptInclude = False
    If MskCgc.Text = "" Then
        MskCgc.Text = Chave
        MskCgc.PromptInclude = True
        XGT_SQL = "UPDATE fabricantes SET fabr_nr_cgc ='" & MskCgc.Text & "' WHERE fabr_cd_codigo =" & CodigoFabricante
        
        Conexao.Execute XGT_SQL
    '    ResFabricante!fabr_nr_cgc = MskCgc.Text
    '    ResFabricante.Update
    End If
    MskCgc.PromptInclude = True

    'ResFabricante.Close

    Conexao.CommitTrans

    Unload Formulario
    Exit Sub

TrataErro:
    Conexao.RollbackTrans

    funTrataErros (ComMensagem)
End Sub
'quando ativa o formulario
Private Sub Form_Activate()
    Set Formulario = FrmFabricantes
    Formulario.Top = 1000
    Formulario.Left = 0
    If MskCgc.Enabled Then
        MskCgc.SetFocus
    End If
End Sub
'quando receber o focu
Private Sub MskFax_GotFocus()
    subSelecionaMSK MskFax
End Sub
'quando receber o focu
Private Sub MskTelefone_GotFocus()
    subSelecionaMSK MskTelefone
End Sub
'quando receber o focu
Private Sub TxtNomeFantasia_LostFocus()
    If TxtRazaoSocial.Text = "" Then
        TxtRazaoSocial.Text = TxtNomeFantasia.Text
    End If
End Sub
'Checagem de campos
Function funChecarCampos() As Boolean
    funChecarCampos = True
    If FunObrigatorioTXT(TxtNomeFantasia, "O Nome é Obrigatório") Then Exit Function
    funChecarCampos = False
End Function


