VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "DAOCustoMedio"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_Ext_KEY = "SavedWithClassBuilder6" ,"Yes"
Attribute VB_Ext_KEY = "Top_Level" ,"Yes"


Option Explicit

Public Sub AlterarCustoMedio(m As Material, valor As Double)

End Sub


Public Function GetValorCustoMedio(m As Material, d As Date, empresa As Integer) As Double()
'VARIAVEIS
    Dim XLT_SQL                 As String           'ARMAZENA QUEREIS LOCAIS
    Dim XLO_CMSALDO             As ADODB.Recordset  'QUERY DE ATUALIZAÇÃO DE SALDO E CM DO ALMOXARIFADO SELECIONADOS
    Dim retVal(0, 0) As Double

        
        
    '1º PARTE DO CALCULO: CONSULTA O CUSTO MEDIO ANTERIOR, CUSTO MEDIO INDEXADO ANTERIOR E SALDO ANTERIOR
    'CUSTO MEDIO ANTERIOR
    'CUSTO MEDIO INDEXADO ANTERIOR
    'SALDO ANTERIOR
    XLT_SQL = "EXEC sp_CalculaCustoMedio '01/01/1900', " & FunNuloData(d, NomeSgbd) & ", " & CStr(m.CodigoReduzido) & ", " & CStr(empresa)
    SubQOpenRecordset XLO_CMSALDO, XLT_SQL, Estatico
    If Not XLO_CMSALDO.EOF Then
        'CUSTO MÉDIO = ((QTD. ANT * CUSTO UNIT ANT) + (QTD COMPRADA * CUSTO UNIT NOVO)) / QTD TOTAL ANT + QTD NOVA
        'CONSIDERAMOS COMO QTDCOMPRADA E CUSTO UNIT NOVO, A ÚLTIMA NOTA ANTES DA NOVA, POIS O CUSTO MÉDIO DA NOVA SERÁ
        'CALCULADO DEPOIS. O CUSTO MÉDIO ENCONTRADO É AQUELE ANTES DA ENTRADA DA NOVA NOTA
        retVal(0, 0) = CDbl(XLO_CMSALDO!CustoMedio)
        retVal(0, 1) = CDbl(XLO_CMSALDO!saldo)
    Else
        retVal(0, 0) = 0
        retVal(0, 1) = 0
    End If
    XLO_CMSALDO.Close
    Set XLO_CMSALDO = Nothing
        
    GetValorCustoMedio = retVal
End Function
Public Function GetValorCustoMedioAjustadoAoFinal(m As Material, d As Date, empresa As Integer, qtdSolicitada As Double) As Double
'VARIAVEIS
    Dim XLT_SQL                 As String           'ARMAZENA QUEREIS LOCAIS
    Dim XLO_CMSALDO             As ADODB.Recordset  'QUERY DE ATUALIZAÇÃO DE SALDO E CM DO ALMOXARIFADO SELECIONADOS
    Dim XLT_RETURNVALUE         As Double
        
        
    '1º PARTE DO CALCULO: CONSULTA O CUSTO MEDIO ANTERIOR, CUSTO MEDIO INDEXADO ANTERIOR E SALDO ANTERIOR
    'CUSTO MEDIO ANTERIOR
    'CUSTO MEDIO INDEXADO ANTERIOR
    'SALDO ANTERIOR
    XLT_SQL = "EXEC sp_CalculaCustoMedio '01/01/1900', " & FunNuloData(d, NomeSgbd) & ", " & CStr(m.CodigoReduzido) & ", " & CStr(empresa)
    SubQOpenRecordset XLO_CMSALDO, XLT_SQL, Estatico
    If Not XLO_CMSALDO.EOF Then
        'CUSTO MÉDIO = ((QTD. ANT * CUSTO UNIT ANT) + (QTD COMPRADA * CUSTO UNIT NOVO)) / QTD TOTAL ANT + QTD NOVA
        'CONSIDERAMOS COMO QTDCOMPRADA E CUSTO UNIT NOVO, A ÚLTIMA NOTA ANTES DA NOVA, POIS O CUSTO MÉDIO DA NOVA SERÁ
        'CALCULADO DEPOIS. O CUSTO MÉDIO ENCONTRADO É AQUELE ANTES DA ENTRADA DA NOVA NOTA
        If CDbl(XLO_CMSALDO!saldo) = 0 Then
        'XLT_RETURNVALUE = CDbl(XLO_CMSALDO!totalcompra - XLO_CMSALDO!totalsaida) / qtdSolicitada
            XLT_RETURNVALUE = CDbl(XLO_CMSALDO!valorsaldo / qtdSolicitada)
        ElseIf CDbl(XLO_CMSALDO!saldo) = qtdSolicitada Then
            'XLT_RETURNVALUE = CDbl(XLO_CMSALDO!totalcompra - XLO_CMSALDO!totalsaida) / qtdSolicitada
            XLT_RETURNVALUE = CDbl(XLO_CMSALDO!valorsaldo / XLO_CMSALDO!saldo)
        Else
            XLT_RETURNVALUE = CDbl(Format(CStr(XLO_CMSALDO!CustoMedio), "#0.00"))
        End If
        
    Else
        XLT_RETURNVALUE = 0
    End If
    XLO_CMSALDO.Close
    Set XLO_CMSALDO = Nothing
        
    GetValorCustoMedioAjustadoAoFinal = XLT_RETURNVALUE
End Function


