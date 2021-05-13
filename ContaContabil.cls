VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "ContaContabil"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_Ext_KEY = "SavedWithClassBuilder6" ,"Yes"
Attribute VB_Ext_KEY = "Top_Level" ,"Yes"
Option Explicit

Private mvarId As Integer 'local copy
Private mvarCodigoReduzido As String 'local copy
Private mvarCodigoEstruturado As String 'local copy
Private mvarCodigoEstruturadoSemMascara As String 'local copy
Private mvarTipoConta As String 'local copy
Private mvarUltimoNivel As Integer 'local copy
Private mvarTamanhoNivel As Integer 'local copy
Friend Property Let TamanhoNivel(ByVal vData As Integer)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.TamanhoNivel = 5
    mvarTamanhoNivel = vData
End Property


Friend Property Get TamanhoNivel() As Integer
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.TamanhoNivel
    TamanhoNivel = mvarTamanhoNivel
End Property



Friend Property Let UltimoNivel(ByVal vData As Integer)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.UltimoNivel = 5
    mvarUltimoNivel = vData
End Property


Friend Property Get UltimoNivel() As Integer
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.UltimoNivel
    UltimoNivel = mvarUltimoNivel
End Property



Public Property Let TipoConta(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.TipoConta = 5
    mvarTipoConta = vData
End Property


Public Property Get TipoConta() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.TipoConta
    TipoConta = mvarTipoConta
End Property



Friend Property Let CodigoEstruturadoSemMascara(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.CodigoEstruturadoSemMascara = 5
    mvarCodigoEstruturadoSemMascara = vData
End Property


Friend Property Get CodigoEstruturadoSemMascara() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.CodigoEstruturadoSemMascara
    CodigoEstruturadoSemMascara = mvarCodigoEstruturadoSemMascara
End Property



Friend Property Let CodigoEstruturado(ByVal vData As String)
'used when assigning a value to the property, on the left side of an assignment.
'Syntax: X.CodigoEstruturado = 5
    mvarCodigoEstruturado = vData
End Property


Friend Property Get CodigoEstruturado() As String
'used when retrieving value of a property, on the right side of an assignment.
'Syntax: Debug.Print X.CodigoEstruturado
    CodigoEstruturado = mvarCodigoEstruturado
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



