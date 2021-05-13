VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "Categoria"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_Ext_KEY = "SavedWithClassBuilder6" ,"Yes"
Attribute VB_Ext_KEY = "Top_Level" ,"Yes"
Option Explicit

Private mvarId As Integer 'local copy
Private mvarDescricao As String 'local copy
Private mvarCodigoEstruturado As String 'local copy
Private mvarUltimoNivel As Integer 'local copy
Private mvarUltimoCodigoEstoque As String 'local copy
Private mvarTamanhoNivel As Integer 'local copy
Private mvarUnidadeOrcado As String 'local copy
'local variable(s) to hold property value(s)
Private mvarContaEstoque As ContaContabil 'local copy
Private mvarContaAplicacao As ContaContabil 'local copy
Friend Property Set ContaAplicacao(ByVal vData As ContaContabil)
'used when assigning an Object to the property, on the left side of a Set statement.
'Syntax: Set x.ContaAplicacao = Form1
    Set mvarContaAplicacao = vData
End Property


Friend Property Get ContaAplicacao() As ContaContabil
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.ContaAplicacao
    Set ContaAplicacao = mvarContaAplicacao
End Property



Friend Property Set ContaEstoque(ByVal vData As ContaContabil)
'used when assigning an Object to the property, on the left side of a Set statement.
'Syntax: Set x.ContaEstoque = Form1
    Set mvarContaEstoque = vData
End Property


Friend Property Get ContaEstoque() As ContaContabil
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.ContaEstoque
    Set ContaEstoque = mvarContaEstoque
End Property



Public Property Let UnidadeOrcado(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.UnidadeOrcado = 5
    mvarUnidadeOrcado = vData
End Property


Public Property Get UnidadeOrcado() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.UnidadeOrcado
    UnidadeOrcado = mvarUnidadeOrcado
End Property



Public Property Let TamanhoNivel(ByVal vData As Integer)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.TamanhoNivel = 5
    mvarTamanhoNivel = vData
End Property


Public Property Get TamanhoNivel() As Integer
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.TamanhoNivel
    TamanhoNivel = mvarTamanhoNivel
End Property



Public Property Let UltimoCodigoEstoque(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.UltimoCodigoEstoque = 5
    mvarUltimoCodigoEstoque = vData
End Property


Public Property Get UltimoCodigoEstoque() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.UltimoCodigoEstoque
    UltimoCodigoEstoque = mvarUltimoCodigoEstoque
End Property



Public Property Let UltimoNivel(ByVal vData As Integer)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.UltimoNivel = 5
    mvarUltimoNivel = vData
End Property


Public Property Get UltimoNivel() As Integer
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.UltimoNivel
    UltimoNivel = mvarUltimoNivel
End Property



Public Property Let CodigoEstruturado(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.CodigoEstruturado = 5
    mvarCodigoEstruturado = vData
End Property


Public Property Get CodigoEstruturado() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.CodigoEstruturado
    CodigoEstruturado = mvarCodigoEstruturado
End Property



Public Property Let Descricao(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.Descricao = 5
    mvarDescricao = vData
End Property


Public Property Get Descricao() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.Descricao
    Descricao = mvarDescricao
End Property



Public Property Let Id(ByVal vData As Integer)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.Id = 5
    mvarId = vData
End Property


Public Property Get Id() As Integer
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.Id
    Id = mvarId
End Property



