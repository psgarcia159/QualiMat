VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "UnidadeFornecimento"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_Ext_KEY = "SavedWithClassBuilder6" ,"Yes"
Attribute VB_Ext_KEY = "Member0" ,"unidadeFornecimento"
Attribute VB_Ext_KEY = "Top_Level" ,"Yes"
Option Explicit

Private mvarCodigo As String 'local copy
Private mvarDefineUnidadePadrao As Boolean 'local copy
Private mvarValorUnidadePadrao As Long 'local copy
Private mvarValorUnidadeFornecimento As Long 'local copy


Friend Property Let ValorUnidadeFornecimento(ByVal vData As Long)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.ValorUnidadeFornecimento = 5
    mvarValorUnidadeFornecimento = vData
End Property


Friend Property Get ValorUnidadeFornecimento() As Long
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.ValorUnidadeFornecimento
    ValorUnidadeFornecimento = mvarValorUnidadeFornecimento
End Property



Friend Property Let ValorUnidadePadrao(ByVal vData As Long)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.ValorUnidadePadrao = 5
    mvarValorUnidadePadrao = vData
End Property


Friend Property Get ValorUnidadePadrao() As Long
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.ValorUnidadePadrao
    ValorUnidadePadrao = mvarValorUnidadePadrao
End Property

Friend Property Let DefineUnidadePadrao(ByVal vData As Boolean)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.DefineUnidadePadrao = 5
    mvarDefineUnidadePadrao = vData
End Property


Friend Property Get DefineUnidadePadrao() As Boolean
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.DefineUnidadePadrao
    DefineUnidadePadrao = mvarDefineUnidadePadrao
End Property



Friend Property Let Codigo(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.Codigo = 5
    mvarCodigo = vData
End Property


Friend Property Get Codigo() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.Codigo
    Codigo = mvarCodigo
End Property


