VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
  Persistable = 0  'NotPersistable
  DataBindingBehavior = 0  'vbNone
  DataSourceBehavior  = 0  'vbNone
  MTSTransactionMode  = 0  'NotAnMTSObject
END
Attribute VB_Name = "DAOCategoria"
Attribute VB_GlobalNameSpace = False
Attribute VB_Creatable = True
Attribute VB_PredeclaredId = False
Attribute VB_Exposed = False
Attribute VB_Ext_KEY = "SavedWithClassBuilder6" ,"Yes"
Attribute VB_Ext_KEY = "Top_Level" ,"Yes"
Option Explicit

Public Sub GetContasDaCategoria(ByRef c As Categoria, ByVal idEmpresa As Integer)
    
    Dim XLT_SQL     As String
    Dim XLO_CHECK   As ADODB.Recordset
    Dim XLI_TAMANHO As Integer
    
    XLI_TAMANHO = InStr(1, XGT_MSKCATEGORIA, ".", 1)
    If XLI_TAMANHO <> 0 Then
        XLT_SQL = "SELECT * FROM CategoriaPlanoContas " & _
                  "WHERE empr_cd_empresa = " & idEmpresa & " AND cate_cd_categoria = " & _
                  "(SELECT cate_cd_categoria FROM categorias " & _
                  "WHERE cate_cd_estruturado LIKE (SELECT LEFT(cate_cd_estruturado, " & XLI_TAMANHO & ") FROM categorias WHERE cate_cd_categoria = " & c.Id & ") + '%' " & _
                  "AND cate_cd_UltNivel = 1) "
                
    Else
        XLT_SQL = "SELECT * FROM CategoriaPlanoContas " & _
                  "WHERE empr_cd_empresa = " & idEmpresa & " AND cate_cd_categoria = " & _
                  "(SELECT cate_cd_categoria FROM categorias " & _
                  "WHERE cate_cd_estruturado LIKE (SELECT cate_cd_estruturado FROM categorias WHERE cate_cd_categoria = " & c.Id & ") + '%' " & _
                  "AND cate_cd_UltNivel = 1) "
    End If
    
    
    SubQOpenRecordset XLO_CHECK, XLT_SQL, Estatico
        
    If Not XLO_CHECK.EOF Then
        If Not IsNull(XLO_CHECK!ctpl_cd_ContaEstoque) And Not IsNull(XLO_CHECK!ctpl_cd_ContaAplicacao) Then
            Set c.ContaAplicacao = New ContaContabil
            c.ContaAplicacao.Id = XLO_CHECK!ctpl_cd_ContaAplicacao
            
            Set c.ContaEstoque = New ContaContabil
            c.ContaEstoque.Id = XLO_CHECK!ctpl_cd_ContaEstoque
        End If
    End If
    
    XLO_CHECK.Clone
    Set XLO_CHECK = Nothing
End Sub

