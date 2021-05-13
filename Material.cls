VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "Material"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_Ext_KEY = "SavedWithClassBuilder6" ,"Yes"
Attribute VB_Ext_KEY = "Top_Level" ,"Yes"
Attribute VB_Ext_KEY = "Member0" ,"Categoria"
Attribute VB_Ext_KEY = "Member1" ,"UnidadesFornecimento"
Option Explicit

'local variable(s) to hold property value(s)
Private mvarId As Integer 'local copy
Private mvarCodigoReduzido As String 'local copy
Private mvarDigito As Integer 'local copy
Private mvarCodigoCompleto As String 'local copy
Private mvarCategoria As Categoria 'local copy
Private mvarNomeBase As String 'local copy
Private mvarNomeGenerico As String 'local copy
Private mvarDescricao As String 'local copy
Private mvarPercentualIPI As Long 'local copy
Private mvarCodigoOrcamento As String 'local copy
Private mvarUnidadesFornecimento As UnidadesFornecimento


Public Property Get UnidadesFornecimento() As UnidadesFornecimento
    If mvarUnidadesFornecimento Is Nothing Then
        Set mvarUnidadesFornecimento = New UnidadesFornecimento
    End If


    Set UnidadesFornecimento = mvarUnidadesFornecimento
End Property


Public Property Set UnidadesFornecimento(vData As UnidadesFornecimento)
    Set mvarUnidadesFornecimento = vData
End Property
Private Sub Class_Terminate()
    Set mvarUnidadesFornecimento = Nothing
End Sub



Friend Property Let CodigoOrcamento(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.CodigoOrcamento = 5
    mvarCodigoOrcamento = vData
End Property


Friend Property Get CodigoOrcamento() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.CodigoOrcamento
    CodigoOrcamento = mvarCodigoOrcamento
End Property



Friend Property Let PercentualIPI(ByVal vData As Long)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.PercentualIPI = 5
    mvarPercentualIPI = vData
End Property


Friend Property Get PercentualIPI() As Long
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.PercentualIPI
    PercentualIPI = mvarPercentualIPI
End Property



Friend Property Let Descricao(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.Descricao = 5
    mvarDescricao = vData
End Property


Friend Property Get Descricao() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.Descricao
    Descricao = mvarDescricao
End Property



Friend Property Let NomeGenerico(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.NomeGenerico = 5
    mvarNomeGenerico = vData
End Property


Friend Property Get NomeGenerico() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.NomeGenerico
    NomeGenerico = mvarNomeGenerico
End Property



Friend Property Let NomeBase(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.NomeBase = 5
    mvarNomeBase = vData
End Property


Friend Property Get NomeBase() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.NomeBase
    NomeBase = mvarNomeBase
End Property



Friend Property Set Categoria(ByVal vData As Categoria)
'used when assigning an Object to the property, on the left side of a Set statement.
'Syntax: Set x.Categoria = Form1
    Set mvarCategoria = vData
End Property


Friend Property Get Categoria() As Categoria
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.Categoria
    Set Categoria = mvarCategoria
End Property



Friend Property Let CodigoCompleto(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.CodigoCompleto = 5
    mvarCodigoCompleto = vData
End Property


Friend Property Get CodigoCompleto() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.CodigoCompleto
    CodigoCompleto = mvarCodigoCompleto
End Property



Public Property Let Digito(ByVal vData As Integer)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.Digito = 5
    mvarDigito = vData
End Property


Public Property Get Digito() As Integer
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.Digito
    Digito = mvarDigito
End Property



Friend Property Let CodigoReduzido(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.CodigoReduzido = 5
    mvarCodigoReduzido = vData
End Property


Friend Property Get CodigoReduzido() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.CodigoReduzido
    CodigoReduzido = mvarCodigoReduzido
End Property



Friend Property Let Id(ByVal vData As Integer)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.Id = 5
    mvarId = vData
End Property


Friend Property Get Id() As Integer
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.Id
    Id = mvarId
End Property



