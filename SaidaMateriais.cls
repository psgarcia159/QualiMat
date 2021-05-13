VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "SaidaMateriais"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_Ext_KEY = "SavedWithClassBuilder6" ,"Yes"
Attribute VB_Ext_KEY = "Top_Level" ,"Yes"
Attribute VB_Ext_KEY = "Member0" ,"ItensSaida"
Option Explicit

Private mvarNumeroRequisicao As String
Private mvarNrNotafiscal As String
Private mvarIdFornecedor  As Integer
Private mvarDataSaida As Date
Private mvarNrLoteContabil As String
Private mvarValor As Double
Private mvarUsuario As Integer
Private mvarNaturezaDocumento As String
Private mvarNumeroSerie As String
Private mvarAplicacaoDireta  As String
Private mvarIdNotaFiscal As Integer
Private mvarEntregue As String
Private mvarItensSaida As ItensSaida
'local variable(s) to hold property value(s)
Private mvarRowState As String 'local copy
'local variable(s) to hold property value(s)
Private mvarCrOrigem As CentroResultado 'local copy
Private mvarCrDestino As CentroResultado 'local copy
'local variable(s) to hold property value(s)
Private mvarNumeroOrdemEntrada As Integer 'local copy
Private mvarNumeroOrdemSaida As Long 'local copy
Friend Property Let NumeroOrdemSaida(ByVal vData As Long)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.NumeroOrdemSaida = 5
    mvarNumeroOrdemSaida = vData
End Property


Friend Property Get NumeroOrdemSaida() As Long
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.NumeroOrdemSaida
    NumeroOrdemSaida = mvarNumeroOrdemSaida
End Property



Friend Property Let NumeroOrdemEntrada(ByVal vData As Integer)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.NumeroOrdemEntrada = 5
    mvarNumeroOrdemEntrada = vData
End Property


Friend Property Get NumeroOrdemEntrada() As Integer
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.NumeroOrdemEntrada
    NumeroOrdemEntrada = mvarNumeroOrdemEntrada
End Property




Friend Property Set CrDestino(ByVal vData As CentroResultado)
'used when assigning an Object to the property, on the left side of a Set statement.
'Syntax: Set x.CrDestino = Form1
    Set mvarCrDestino = vData
End Property


Friend Property Get CrDestino() As CentroResultado
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.CrDestino
    Set CrDestino = mvarCrDestino
End Property



Friend Property Set CrOrigem(ByVal vData As CentroResultado)
'used when assigning an Object to the property, on the left side of a Set statement.
'Syntax: Set x.CrOrigem = Form1
    Set mvarCrOrigem = vData
End Property


Friend Property Get CrOrigem() As CentroResultado
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.CrOrigem
    Set CrOrigem = mvarCrOrigem
End Property

Friend Sub GetValoresContabilizacao(ByRef VLX_CONTCAT As XArrayDB, contaEstoque As ContaContabil, contaAplicacao As ContaContabil, valor As Double)
    Dim XLT_CONTAESTOQUE As String
    Dim XLT_CONTAAPLICACAO  As String
    Dim XLI_CATEGORIA As Integer
    Dim XLI_X As Integer
    Dim XLF_VLITEM As Double
    
    
    
    
    For XGI_INDICE = 1 To Me.ItensSaida.Count
            XLT_CONTAAPLICACAO = ""
            XLT_CONTAESTOQUE = ""
                      
            If VLX_CONTCAT(0, 0) = Empty Then
            
                XLT_CONTAAPLICACAO = contaAplicacao.Id
                XLT_CONTAESTOQUE = contaEstoque.Id
                
                VLX_CONTCAT(0, 0) = contaAplicacao.Id
                VLX_CONTCAT(0, 1) = contaEstoque.Id
                VLX_CONTCAT(0, 2) = valor
            Else
                XLI_CATEGORIA = -1
                For XLI_X = 0 To VLX_CONTCAT.UpperBound(1)
                    
                    If XLT_CONTAAPLICACAO = VLX_CONTCAT(XLI_X, 0) And XLT_CONTAESTOQUE = VLX_CONTCAT(XLI_X, 1) Then
                        
                        XLI_CATEGORIA = XLI_X
                        Exit For
                        
                    End If
                Next
                If XLI_CATEGORIA = -1 Then
                    
                    VLX_CONTCAT.Insert 1, VLX_CONTCAT.UpperBound(1) + 1
                    
                    XLI_CATEGORIA = VLX_CONTCAT.UpperBound(1)
                    
                    XLT_CONTAAPLICACAO = contaAplicacao.Id
                    XLT_CONTAESTOQUE = contaEstoque.Id
                    
                    VLX_CONTCAT(XLI_CATEGORIA, 0) = XLT_CONTAAPLICACAO
                    VLX_CONTCAT(XLI_CATEGORIA, 1) = XLT_CONTAESTOQUE
                    VLX_CONTCAT(XLI_CATEGORIA, 2) = valor
                Else
                    VLX_CONTCAT(XLI_CATEGORIA, 2) = VLX_CONTCAT(XLI_CATEGORIA, 2) + XLF_VLITEM
                End If
                
            End If
    Next
    

End Sub

Friend Property Let RowState(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.RowState = 5
    mvarRowState = vData
End Property


Friend Property Get RowState() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.RowState
    RowState = mvarRowState
End Property

Public Property Get ItensSaida() As ItensSaida
    If mvarItensSaida Is Nothing Then
        Set mvarItensSaida = New ItensSaida
    End If

    Set ItensSaida = mvarItensSaida
End Property

Public Property Set ItensSaida(vData As ItensSaida)
    Set mvarItensSaida = vData
End Property

Private Sub Class_Terminate()
    Set mvarItensSaida = Nothing
End Sub


Friend Property Let NumeroRequisicao(ByVal vData As String)
    mvarNumeroRequisicao = vData
End Property

Friend Property Get NumeroRequisicao() As String
    NumeroRequisicao = mvarNumeroRequisicao
End Property


Friend Property Let NotaFiscal(ByVal vData As String)
    mvarNrNotafiscal = vData
End Property

Friend Property Get NotaFiscal() As String
    NotaFiscal = mvarNrNotafiscal
End Property


Friend Property Let Fornecedor(ByVal vData As Integer)
    mvarIdFornecedor = vData
End Property

Friend Property Get Fornecedor() As Integer
    Fornecedor = mvarIdFornecedor
End Property

Friend Property Let DataSaida(ByVal vData As Date)
    mvarDataSaida = vData
End Property

Friend Property Get DataSaida() As Date
    DataSaida = mvarDataSaida
End Property

Friend Property Let NumeroLoteContabil(ByVal vData As String)
    mvarNrLoteContabil = vData
End Property

Friend Property Get NumeroLoteContabil() As String
    DataSaida = mvarNrLoteContabil
End Property

Friend Property Let valor(ByVal vData As Double)
    mvarValor = vData
End Property

Friend Property Get valor() As Double
    valor = mvarValor
End Property

Friend Property Let Usuario(ByVal vData As Integer)
    mvarUsuario = vData
End Property

Friend Property Get Usuario() As Integer
    Usuario = mvarUsuario
End Property

Friend Property Let NaturezaDocumento(ByVal vData As String)
    mvarNaturezaDocumento = vData
End Property

Friend Property Get NaturezaDocumento() As String
    NaturezaDocumento = mvarNaturezaDocumento
End Property

Friend Property Let NumeroSerie(ByVal vData As String)
    mvarNumeroSerie = vData
End Property

Friend Property Get NumeroSerie() As String
    NumeroSerie = mvarNumeroSerie
End Property

Friend Property Let AplicacaoDireta(ByVal vData As String)
    mvarAplicacaoDireta = vData
End Property

Friend Property Get AplicacaoDireta() As String
    AplicacaoDireta = mvarAplicacaoDireta
End Property

Friend Property Let NotaFiscalId(ByVal vData As Integer)
    mvarIdNotaFiscal = vData
End Property

Friend Property Get NotaFiscalId() As Integer
    NotaFiscalId = mvarIdNotaFiscal
End Property

Friend Property Let Entregue(ByVal vData As String)
    mvarEntregue = vData
End Property

Friend Property Get Entregue() As String
    Entregue = mvarEntregue
End Property
