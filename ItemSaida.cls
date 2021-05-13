VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "ItemSaida"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_Ext_KEY = "SavedWithClassBuilder6" ,"Yes"
Attribute VB_Ext_KEY = "Top_Level" ,"Yes"
Attribute VB_Ext_KEY = "Member0" ,"Material"
Option Explicit

'local variable(s) to hold property value(s)
Private mvarMaterial As Material 'local copy
Private mvarNaturezaItem As String 'local copy
Private mvarId As Integer 'local copy
Private mvarValorUnitario As Double 'local copy
Private mvarValorUnitarioIndexado As Double 'local copy
Private mvarDataMovimento As Date 'local copy
Private mvarCodigoMovimentoEstoque As Double 'local copy
Private mvarDataEntrega As Date 'local copy
Private mvarQuantidadeSaidaComprado As Double 'local copy
Private mvarQuantidadeSaidaDoado As Double 'local copy
Private mvarQuantidadeSaidaConsignado As Double 'local copy
'local variable(s) to hold property value(s)

Friend Property Get QuantidadeSolicitada() As Double
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.QuantidadeSolicitada
    QuantidadeSolicitada = mvarQuantidadeSaidaComprado + mvarQuantidadeSaidaDoado + mvarQuantidadeSaidaConsignado
End Property




Friend Property Let SaldoConsignado(ByVal vData As Double)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.QuantidadeSaidaConsignado = 5
    mvarQuantidadeSaidaConsignado = vData
End Property


Friend Property Get SaldoConsignado() As Double
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.QuantidadeSaidaConsignado
    SaldoConsignado = mvarQuantidadeSaidaConsignado
End Property



Friend Property Let SaldoDoado(ByVal vData As Double)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.QuantidadeSaidaDoado = 5
    mvarQuantidadeSaidaDoado = vData
End Property


Friend Property Get SaldoDoado() As Double
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.QuantidadeSaidaDoado
    SaldoDoado = mvarQuantidadeSaidaDoado
End Property



Friend Property Let SaldoComprado(ByVal vData As Double)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.QuantidadeSaidaComprado = 5
    mvarQuantidadeSaidaComprado = vData
End Property


Friend Property Get SaldoComprado() As Double
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.QuantidadeSaidaComprado
    SaldoComprado = mvarQuantidadeSaidaComprado
End Property




Friend Property Let DataEntrega(ByVal vData As Date)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.DataEntrega = 5
    mvarDataEntrega = vData
End Property


Friend Property Get DataEntrega() As Date
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.DataEntrega
    DataEntrega = mvarDataEntrega
End Property



Friend Property Let CodigoMovimentoEstoque(ByVal vData As Double)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.CodigoMovimentoEstoque = 5
    mvarCodigoMovimentoEstoque = vData
End Property


Friend Property Get CodigoMovimentoEstoque() As Double
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.CodigoMovimentoEstoque
    CodigoMovimentoEstoque = mvarCodigoMovimentoEstoque
End Property



Friend Property Let DataMovimento(ByVal vData As Date)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.DataMovimento = 5
    mvarDataMovimento = vData
End Property


Friend Property Get DataMovimento() As Date
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.DataMovimento
    DataMovimento = mvarDataMovimento
End Property



Friend Property Let ValorUnitarioIndexado(ByVal vData As Double)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.ValorUnitarioIndexado = 5
    mvarValorUnitarioIndexado = vData
End Property


Friend Property Get ValorUnitarioIndexado() As Double
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.ValorUnitarioIndexado
    ValorUnitarioIndexado = mvarValorUnitarioIndexado
End Property

Friend Property Let ValorUnitario(ByVal vData As Double)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.ValorUnitario = 5
    mvarValorUnitario = vData
End Property


Friend Property Get ValorUnitario() As Double
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.ValorUnitario
    ValorUnitario = mvarValorUnitario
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



Friend Property Let NaturezaItem(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.NaturezaItem = 5
    mvarNaturezaItem = vData
End Property


Friend Property Get NaturezaItem() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.NaturezaItem
    NaturezaItem = mvarNaturezaItem
End Property



Friend Property Set Material(ByVal vData As Material)
'used when assigning an Object to the property, on the left side of a Set statement.
'Syntax: Set x.Material = Form1
    Set mvarMaterial = vData
End Property


Friend Property Get Material() As Material
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.Material
    Set Material = mvarMaterial
End Property



