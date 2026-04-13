<!-- #include virtual="gerencial_foto/includes/xqrtopqqetyynmkgfdconexao.asp" -->
<%
If Session("COD_VENDEDOR") = Empty Then
Session.Abandon()
Response.Redirect("index.asp")
End if

Dim COD_VENDEDOR, NOME_VENDEDOR
Dim COD_PRODUCAO, DESCRICAO
COD_VENDEDOR = Session("COD_VENDEDOR")
COD_PRODUCAO = Request.QueryString("COD_PRODUCAO")
DESCRICAO = Request.QueryString("DESCRICAO")
DIM msg
msg = ""

'Encontra nome do vendedor
AbrirConexao()

	Set rs = objConexao.Execute("SELECT NOME_VENDEDOR FROM TB_VENDEDORES where COD_VENDEDOR = "&COD_VENDEDOR)
	
		If not rs.Eof then
			NOME_VENDEDOR = rs(0)	
		End If
	
	rs.Close()
	Set rs = Nothing	

FecharConexao()
'--------------------------------------


function buscaMotivoAnterior ( cod_contrato, conexao_aberta)

	if not conexao_aberta then
		AbrirConexao
	end if


	Dim rs, cod_boletim, retorno 

	if cod_contrato <> "" then
		set rs = objConexao.Execute("SELECT cod_boletim_informativo FROM VW_TB_BOLETIM_INFORMATIVO_CONTRATOS WHERE cod_contrato = "&sqlNumero(cod_contrato))
		if not rs.Eof then
			cod_boletim = rs(0)
		end if 
		rs.Close
		set rs = Nothing
	end if

	if not conexao_aberta then
		FecharConexao
	end if

	if cod_boletim <> "" then
		retorno = "<a href='boletins_imprimir.asp?c="&cod_boletim&"' target='_blank'>Clique aqui para Visualizar o boletim.</a>"
	else
		retorno = "Boletim não encontrado"
	end if
	buscaMotivoAnterior = retorno
end function



if Request.form("c") <> "" then
	msg = buscaMotivoAnterior(Request.form("c"), false)
end if


%>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
<head>
<meta http-equiv="Content-Type" content="text/html; charset=iso-8859-1" />
<link type="text/css" rel="stylesheet" href="css/principal.css" media="screen"></link>
<title>Loja Virtual - Stillo's Produções e Eventos</title>
<style type="text/css">
<!--
.style3 {
	font-size: 13px;
	font-weight: bold;
}

.input-grande{
	font-size: 20px;

}

-->
</style>
</head>	
</script>


<body>
<table width="690" align="center" cellpadding="0" cellspacing="0" id="tb_p">
<tr>
<td width="688"><img src="imagens/cabecalho.jpg" width="688" height="109" /></td>
</tr>

<!-- #include virtual="loja/includes/menu.asp" -->
<tr>
	<td style="font-size:16px; color:#CC0000; padding:15px">
		<strong>
			Busca de boletins de vendas
		</strong>
	</td>
</tr>


<tr>
	<td style="font-size:16px; color:#CC0000; padding:15px; text-align:center;">
		<strong>
			<%=msg%>
		</strong>
	</td>
</tr>


<tr>
<td align="center">

<form action="" method="post" >

<table align="center">
	<tr>
		<td align="left">
			Código do Contrato:
		</td>
	</tr>
	<tr>
		<td align="center">
			<input type="text" value="<%=Request.form("c")%>" class='input-grande' name='c' />
		</td>
	</tr>
	<tr>
		<td align="left">
			<input type='submit' value='Visualizar'>
		</td>
	</tr>	
</table>

</form>


</td>
</tr>
</table>

</body>
</html>
