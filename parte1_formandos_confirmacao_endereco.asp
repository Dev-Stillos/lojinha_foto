<!-- #include virtual="gerencial_foto/includes/xqrtopqqetyynmkgfdconexao.asp" -->
<%
Dim COD_VENDEDOR, COD_PEDIDO
COD_VENDEDOR = Session("COD_VENDEDOR")
COD_PEDIDO = criptografar(Request.QueryString("cod_pedido"))
'Response.Write(COD_PEDIDO)

If Session("COD_VENDEDOR") = Empty Then
	Session.Abandon()
	Response.Redirect("index.asp")
End if

'Verifica se o pedido não está finalizado
AbrirConexao()

Dim rsPedido

	Set rsPedido = objConexao.Execute("SELECT FINALIZA_VENDEDOR FROM TB_PEDIDOS WHERE COD_PEDIDO="&COD_PEDIDO)
	
		If not rsPedido.Eof then
			If rsPedido("FINALIZA_VENDEDOR") = 1 Then
				Session.Abandon()
				Response.Redirect("index.asp")
			End If          
		Else
			Session.Abandon()
			Response.Redirect("index.asp")
		End If
	
	rsPedido.Close()
	Set rsPedido = Nothing

FecharConexao()
'--------------------------------------
%>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
<head>
	<meta http-equiv="Content-Type" content="text/html; chars44=iso-8859-1" />
	<noscript>
		<meta http-equiv="Refresh" content="1;url=/gerencial_foto/noscript.asp">
	</noscript>
	
	<title>Loja Virtual - Stillo's Produções e Eventos</title>
	<link rel="stylesheet" type="text/css" href="css/bootstrap.min.css" />
	<script type="text/javascript" src='js/jquery-1.11.2.min.js'></script>
	<script type="text/javascript" src='js/bootstrap.min.js'></script>
	<link type="text/css" rel="stylesheet" href="css/principal.css" />
	<!-- #include virtual="loja/includes/scripts.asp" --> 
	<script type="text/javascript" src='js/js_confirmacao_endereco.js'></script>
</head>
<body>
<table id="tb_p" align="center" cellpadding="0" cellspacing="0">
<tr>
<td><img src="imagens/cabecalho.jpg" width="688" height="109" /></td>
</tr>
<tr>
<td>
	<div align="center">

		<p><img style="pa" src="imagens/2_passo.jpg" width="688" height="80" /></p>
	</div></td>
</tr>
<tr>
<td align="center">
<div>
	<p align="center" style="padding-top:5px;"><span class="style2">Confirma&ccedil;&atilde;o de Dados Cadastrais</span> </p>
	<span class="style1">Aten&ccedil;&atilde;o os dados cadastrais do(s) formando(s) abaixo permanecem da mesma forma?</span>
	<p align="left">
	<%
	AbrirConexao()
	
	Dim sql, rs
	
	sql = "SELECT TB_FICHAS_IDENTIFICACAO.COD_PRODUCAO, TB_FICHAS_IDENTIFICACAO.ALBUM, TB_FICHAS_IDENTIFICACAO.INICIAL, TB_FICHAS_IDENTIFICACAO.BRINDE, "&_
		"TB_FICHAS_IDENTIFICACAO.PRODUTO_AGREGADO, TB_FICHAS_IDENTIFICACAO.NOME_FORMANDO, TB_FICHAS_IDENTIFICACAO.COMISSAO, "&_
		"TB_PEDIDOS_FORMANDOS.COD_FORMANDO "&_
		"FROM TB_FICHAS_IDENTIFICACAO INNER JOIN TB_PEDIDOS_FORMANDOS ON "&_
		"TB_FICHAS_IDENTIFICACAO.COD_FORMANDO = TB_PEDIDOS_FORMANDOS.COD_FORMANDO "&_
		"WHERE TB_PEDIDOS_FORMANDOS.COD_PEDIDO = "&COD_PEDIDO
			'Response.Write(sql)
	Set rs = objConexao.Execute(sql)
									
		While not rs.Eof
	%>
	<table width="98%" border="1" align="center"    cellpadding="5" style="border-collapse:collapse">
<tr bgcolor="whitesmoke">
		<td width="100%"><div align="center" class="style3">
			<div align="left"><%=rs("NOME_FORMANDO")%></div>
		</div></td>
		</tr>
<tr bgcolor="whitesmoke">
	<td>
	<%
	Set rs18 = objConexao.Execute("SELECT * FROM TB_FICHAS_IDENTIFICACAO_ENDERECO_FORMANDO WHERE COD_FORMANDO="&rs("COD_FORMANDO")&" ORDER BY DATA_CADASTRO DESC LIMIT 1")
	if not rs18.Eof then
	%>
	<table width="100%" border="0" cellspacing="2" cellpadding="2">
		<tr>
			<td width="18%"><div align="left"><strong>Endere&ccedil;o:</strong></div></td>
			<td width="82%"><div align="left"><%=rs18("ENDERECO")%>&nbsp;</div></td>
		</tr>
		<tr>
			<td><div align="left"><strong>Bairro:</strong></div></td>
			<td><div align="left"><%=rs18("BAIRRO")%>&nbsp;</div></td>
		</tr>
				<tr>
			<td><div align="left"><strong>CEP:</strong></div></td>
			<td><div align="left"><%=rs18("CEP")%>&nbsp;</div></td>
		</tr>
		<tr>
			<td><div align="left"><strong>Cidade:</strong></div></td>
			<td><div align="left"><%=rs18("CIDADE")%>&nbsp;</div></td>
		</tr>
		<tr>
			<td><div align="left"><strong>Estado:</strong></div></td>
			<td><div align="left"><%=rs18("ESTADO")%>&nbsp;</div></td>
		</tr>

		<tr>
			<td><div align="left"><strong>Fone Residencial:</strong></div></td>
			<td><div align="left"><%=rs18("FONE_RES")%>&nbsp;</div></td>
		</tr>
		<tr>
			<td><div align="left"><strong>Fone Celular:</strong></div></td>
			<td><div align="left"><%=rs18("FONE_CEL")%>&nbsp;</div></td>
		</tr>

		<%
		set rsEntrega = objConexao.Execute("SELECT * FROM TB_FICHAS_IDENTIFICACAO_ENDERECO_FORMANDO_ENTREGA WHERE COD_FORMANDO = "&rs18("COD_FORMANDO"))
		if not rsEntrega.Eof then
			%>
				<tr>
					<td colspan="2" align="center" style="font-size:14px;">
						<button onclick="modalEnderecoEntrega(<%=COD_PEDIDO%>,<%=rsEntrega(0)%>)">Visualizar endereco de entrega</button>
					</td>
				</tr>
			<%
		end if
		rsEntrega.close
		set rsEntrega = Nothing

		%>

	</table>
	<%
	end if
	rs18.Close
	Set rs18 = Nothing
	%>
	</td>
</tr>
</table>
<br />&nbsp;
	<%
			rs.MoveNext()
		Wend
		
		rs.Close()
		Set rs = Nothing

'LSITAREMOS TODOS OS ENDERECOS DE ENTREGA
	FecharConexao()
	%>
	<input name="COD_PEDIDO" type="hidden" value="<%=Request.QueryString("COD_PEDIDO")%>" />
		<p align="center" style="margin:0px">
			<input name="btnSim" type="button" onclick="location.href='parte1_formandos_confirmacao_endereco_novo.asp?cod_pedido=<%=criptografar(COD_PEDIDO)%>'" id="btnAvancar" value="    Não    " />&nbsp;&nbsp;&nbsp;&nbsp;
			<input name="btnAvancar" type="button" onclick="confirma('<%=criptografar(COD_PEDIDO)%>')" id="btnAvancar" value="    Sim    " /><br /><br />
			<input name="btnAvancar" type="button" onclick="modalEnderecoEntrega(<%=COD_PEDIDO%>,0)" id="btnAvancar" value="Incluir endereço de entrega" />
		</p>
	</p>
</div>
</td>
</tr>
</table>
<!-- #include file="rodape.asp" -->
<div class="modal fade" id='modalEnderecoEntrega'>
  <div class="modal-dialog">
    <div class="modal-content">
      <div class="modal-header">
        <button type="button" class="close" data-dismiss="modal" aria-label="Close"><span aria-hidden="true">&times;</span></button>
        <h4 class="modal-title">Endereço de entrega</h4>
      </div>
      <div class="modal-body">
        <iframe src="/loja/cadastrar_endereco_entrega.asp" frameborder='0' width="100%" height="350px" id='iframeEnderecoEntrega'></iframe>
      </div>
      <div class="modal-footer">
      </div>
    </div><!-- /.modal-content -->
  </div><!-- /.modal-dialog -->
</div><!-- /.modal -->
</body>
</html>