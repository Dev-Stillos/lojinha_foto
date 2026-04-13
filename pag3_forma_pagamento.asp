<!-- #include virtual="gerencial_foto/includes/xqrtopqqetyynmkgfdconexao.asp" -->
<!-- #include virtual="gerencial_foto/includes/classe_fechamento.asp" -->
<!-- #include virtual="gerencial_foto/includes/classe_modulo_ppv.asp" -->
<%
Dim COD_VENDEDOR, COD_PEDIDO, TOTAL_PAGO_EM_PRODUTOS, CHAVE_AVANCAR, EM_DINHEIRO, PEDIDO_EXTRA
'Chave AVANCAR nada mais é que o controle se há produtos agregados pendentes, se houver não permite que o usuário avance.
'Inicia válido
CHAVE_AVANCAR = 1
COD_VENDEDOR = Session("COD_VENDEDOR")
TOTAL_PAGO_EM_PRODUTOS = 0
COD_PEDIDO = criptografar(Request.QueryString("cod_pedido"))

If Session("COD_VENDEDOR") = Empty Then
Session.Abandon()
Response.Redirect("index.asp")
End if

'Verifica se o pedido não está finalizado
AbrirConexao()

Dim rsPedido

	Set rsPedido = objConexao.Execute("SELECT FINALIZA_VENDEDOR, PAGAMENTO_EM_DINHEIRO, PEDIDO_EXTRA, QTD_PARCELAS FROM TB_PEDIDOS WHERE COD_PEDIDO="&COD_PEDIDO)
	
		If not rsPedido.Eof then
			If rsPedido("FINALIZA_VENDEDOR") = 1 Then
				Session.Abandon()
				Response.Redirect("index.asp")
			End If
			PEDIDO_EXTRA = rsPedido("PEDIDO_EXTRA")
			EM_DINHEIRO = formatNumber(0&rsPedido("PAGAMENTO_EM_DINHEIRO"))
			QTD_PARCELAS = rsPedido("QTD_PARCELAS")
		Else
			Session.Abandon()
			Response.Redirect("index.asp")
			
		End If
	
	rsPedido.Close()
	Set rsPedido = Nothing	

FecharConexao()
'--------------------------------------
Dim chave, msg, novo, TOTAL_GERAL, TOTAL_CARTAO, TOTAL_CHEQUE, PARCIAL_CHEQUE, PARCIAL_CARTAO, ARREDONDAMENTO
Dim comando, fp, id

comando = Request.QueryString("comando")
fp = Request.QueryString("fp")
id = formatNumber(Request.QueryString("id"))
chave = Request.QueryString("z")

'TB_FOTO_VENDA_CHEQUES
Dim BANCO_1, AGENCIA_1, CONTA_CORRENTE_1, VALOR_1, BOM_PARA_1, NOME_1, CPF_1, SE_TERCEIRO_1, FONE_1

'TB_FOTO_VENDA_CARTAO 
Dim VALOR, PARCELAS, NOME_TITULAR, GRAU_PARENTESCO, AUTENTICACAO, DOCUMENTO, DATA_AUTENTICACAO

msg = Request.QueryString("msg")
novo = Request.QueryString("n")
'----------------------------------------------------
'Formas de pagamento redirecionar
If Request.Form("ADD_FORMA_PAG_BOT") = "Adicionar" And Request.Form("ADD_FORMA_PAGAMENTO") = "Cheque" then

	Response.Redirect("pag3_forma_pagamento_cheque.asp?cod_pedido="&criptografar(COD_PEDIDO))

elseIf Request.Form("ADD_FORMA_PAG_BOT") = "Adicionar" And Request.Form("ADD_FORMA_PAGAMENTO") = "Cartão de Crédito" then

	Response.Redirect("pag3_forma_pagamento_cartao.asp?cod_pedido="&criptografar(COD_PEDIDO))

elseIf Request.Form("ADD_FORMA_PAG_BOT") = "Adicionar" And Request.Form("ADD_FORMA_PAGAMENTO") = "Boleto" then

	Response.Redirect("pag3_forma_pagamento_boleto.asp?cod_pedido="&criptografar(COD_PEDIDO))

end if
'Gravar em dinheiro
If Request.Form("EM_DINHEIRO_NOVO") <> Empty then

AbrirConexao()
	objConexao.Execute("UPDATE TB_PEDIDOS SET PAGAMENTO_EM_DINHEIRO = '"&sqlNumero(Request.Form("EM_DINHEIRO_NOVO"))&"' WHERE COD_PEDIDO = "&COD_PEDIDO&" LIMIT 1")
	msg = "incluir"

FecharConexao()
	
	Response.Redirect("pag3_forma_pagamento.asp?cod_pedido="&criptografar(COD_PEDIDO)&"&n=n")
		
End if
'ALTERAÇÕES
'Dinheiro
'///////////////////
	'Alterar
	If comando = "alterar" and fp = "d" and Request.Form("EM_DINHEIRO_NOVO_ALTERAR") <> Empty then
		
		if Request.Form("EM_DINHEIRO_NOVO_ALTERAR") <> Empty then
		AbrirConexao()
		objConexao.Execute("UPDATE TB_PEDIDOS SET PAGAMENTO_EM_DINHEIRO = '"&sqlNumero(Request.Form("EM_DINHEIRO_NOVO_ALTERAR"))&"' WHERE COD_PEDIDO = "&COD_PEDIDO&" LIMIT 1")
		FecharConexao()
		Response.Redirect("pag3_forma_pagamento.asp?cod_pedido="&criptografar(COD_PEDIDO)&"&n=n")
		end if
		
	end if	
	'Excluir
	If comando = "excluir" and fp = "d" and Request.Form("Excluir_EXCLUIR_dinheiro") = "Excluir" then
	
	AbrirConexao()
	objConexao.Execute("UPDATE TB_PEDIDOS SET PAGAMENTO_EM_DINHEIRO = '0' WHERE COD_PEDIDO = "&COD_PEDIDO&" LIMIT 1")
	FecharConexao()
	Response.Redirect("pag3_forma_pagamento.asp?cod_pedido="&criptografar(COD_PEDIDO)&"&n=n")
	
	end if
	
'////////////////////////
'Cartão
	If comando = "excluir" and fp = "c" and Request.Form("Excluir_EXCLUIR_cartao") = "Excluir" then

	AbrirConexao()
	objConexao.Execute("DELETE FROM TB_PEDIDOS_CARTAO WHERE COD_PEDIDO_CARTAO = "&Request.QueryString("id")&" LIMIT 1")
	FecharConexao()
	Response.Redirect("pag3_forma_pagamento.asp?cod_pedido="&criptografar(COD_PEDIDO)&"&n=n")

	end if



'BOleto
	If comando = "excluir" and fp = "b" and Request.Form("Excluir_EXCLUIR_boleto") = "Excluir" then

	AbrirConexao()
	objConexao.Execute("DELETE FROM TB_PEDIDOS_BOLETOS WHERE cod_sacado = "&Request.QueryString("id")&" ")
	objConexao.Execute("DELETE FROM TB_SACADOS_ENDERECOS WHERE cod_sacado = "&Request.QueryString("id")&" LIMIT 1")
	objConexao.Execute("DELETE FROM TB_SACADOS WHERE cod_sacado = "&Request.QueryString("id")&" LIMIT 1")

	objConexao.Execute("UPDATE TB_PEDIDOS SET cod_sacado = null WHERE cod_sacado = "&Request.QueryString("id")&" LIMIT 1")
	FecharConexao()
	Response.Redirect("pag3_forma_pagamento.asp?cod_pedido="&criptografar(COD_PEDIDO)&"&n=n")

	end if



'Cheque

	'exclusão
	If comando = "excluir" and fp = "ch" and Request.Form("Excluir_EXCLUIR_cheque") = "Excluir" then
	
	AbrirConexao()
	objConexao.Execute("DELETE FROM TB_PEDIDOS_CHEQUE WHERE COD_PEDIDO_CHEQUE = "&Request.QueryString("id")&" LIMIT 1")
	FecharConexao()
	Response.Redirect("pag3_forma_pagamento.asp?cod_pedido="&criptografar(COD_PEDIDO)&"&n=n")
	
	end if



'----------------------------------------------------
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
	font-size: 14px;
	font-weight: bold;
}
.style5 {font-size: 18px}
-->
</style>
</head>
<script language="javascript">
function mClk(src, url)
{    
				//if(event.srcElement.tagName=='TD')
				//	{
				//		src.children.tags('A')[0].click(); 
				//	}
			location.href = url;
}
<%If Request.Form("ADD_FORMA_PAG_BOT") = "Adicionar" And Request.Form("ADD_FORMA_PAGAMENTO") = "Dinheiro" then%>
function validaFormDinheiro(){

		d = document.addDinheiro
		if (d.EM_DINHEIRO_NOVO.value == ""){
		alert("Digite o valor em dinheiro");	
		d.EM_DINHEIRO_NOVO.focus();
		return false;
		}
<%end if%>
<%If comando = "alterar" and fp = "d" then%>
function validaFormDinheiro2(){

		d = document.alterarDinheiro
		if (d.EM_DINHEIRO_NOVO_ALTERAR.value == "" || d.EM_DINHEIRO_NOVO_ALTERAR.value == 0){
			alert("Preencha o campo valor em dinheiro!");	
			d.EM_DINHEIRO_NOVO_ALTERAR.focus();
			return false;
		}

}
<%end if%>

</script>
<body>
<table width="690" align="center" cellpadding="0" cellspacing="0" id="tb_p">
<tr>
<td width="688"><img src="imagens/cabecalho.jpg" width="688" height="109" /></td>
</tr>
<tr>
<td><img style="padding-top:20px" src="imagens/3_passo.jpg" width="688" height="80" /></td>
</tr>

<tr>
<td align="center">
<div id="tb_principal">
	  <table width="98%" border="1" align="center" 	cellpadding="2" style="border-collapse:collapse; background-color:#FDF4D5">
<tr>

    <td width="28%"><div align="center"><strong>C&oacute;d. Formando </strong></div></td>
    <td width="26%"><div align="center"><strong>&Aacute;lbum</strong></div></td>
    <td width="46%"><div align="center"><strong>Formando</strong></div></td>
  </tr>
  <%
  Dim rsFormana
  AbrirConexao()
  Set rsFormana = objConexao.Execute("SELECT TB_FICHAS_IDENTIFICACAO.ALBUM, TB_FICHAS_IDENTIFICACAO.NOME_FORMANDO, TB_PEDIDOS_FORMANDOS.COD_FORMANDO "&_
									"FROM TB_FICHAS_IDENTIFICACAO "&_
									"INNER JOIN TB_PEDIDOS_FORMANDOS ON TB_FICHAS_IDENTIFICACAO.COD_FORMANDO = TB_PEDIDOS_FORMANDOS.COD_FORMANDO "&_
									"WHERE TB_PEDIDOS_FORMANDOS.COD_PEDIDO="&COD_PEDIDO&" ORDER BY TB_FICHAS_IDENTIFICACAO.NOME_FORMANDO")
  While not rsFormana.Eof
  %>  
  	<tr>
    <td><div align="center"><%=digito(rsFormana("COD_FORMANDO"))%></div></td>
    <td><div align="center"><%=rsFormana("ALBUM")%></div></td>
    <td><div align="left"><%=rsFormana("NOME_FORMANDO")%></div></td>
  </tr>
  <%
  rsFormana.MoveNext()
  Wend
  
  rsFormana.Close()
  Set rsFormana = Nothing
  FecharConexao()
  %>
</table>

<%If not Request.Form("ADD_FORMA_PAGAMENTO") = "Dinheiro" then%>
	
	<form method="post">
					<table width="600" border="0" align="center" cellpadding="3" cellspacing="3">
					  <tr>
						<td width="32%"><div align="right"><strong>Forma de Pagamento</strong><strong>:</strong></div></td>
						<td width="41%">
						  <div align="left">
						    <select name="ADD_FORMA_PAGAMENTO">
                              <option selected="selected" value="">---</option>
                              <%if EM_DINHEIRO =< 0 then%>
						      <option value="Dinheiro">Dinheiro</option>
						      <%end if%>
						      <%if EM_BOLETO =< 0 then%>
						      <option value="Boleto">Boleto</option>
						      <%end if%>
                              <option value="Cheque">Cheque</option>
                              <option value="Cartão de Crédito">Cart&atilde;o de Cr&eacute;dito</option>
                            </select>
						  </div></td>
						<td width="27%"><div align="center">
						  <input type="submit" name="ADD_FORMA_PAG_BOT" value="Adicionar" />
						</div></td>
					  </tr>
					  <tr>
					    <td><div align="right"><strong>Qtd. de Parcelas:</strong></div></td>
					    <td colspan="2"><div align="left" style="font-size:15px;"><%=QTD_PARCELAS%></div></td>
				      </tr>
					</table>
</form>
<%if comando = "alterar" then%>
<table width="50%" border="0" cellspacing="0" cellpadding="0">
  <tr>
    <td><p align="center"><span class="style1">Altera&ccedil;&atilde;o de Forma de Pagamento</span><br />Para alterar clique no bot&atilde;o &quot;<strong>Alterar</strong>&quot;<br />
      <input name="button" type="button" onclick="mClk('','pag3_forma_pagamento.asp?cod_pedido=<%=criptografar(COD_PEDIDO)%>')" value="Voltar" />
    </p>
     </td>
  </tr>
</table>
<%elseif comando = "excluir" then%>
<table width="50%" border="0" cellspacing="0" cellpadding="0">
  <tr>
    <td><p align="center"><span class="style1">Exclus&atilde;o de Forma de Pagamento</span><br />
        Para alterar clique no bot&atilde;o &quot;<strong>Excluir</strong>&quot;<br />
      <input name="button" type="button" onclick="mClk('','pag3_forma_pagamento.asp?cod_pedido=<%=criptografar(COD_PEDIDO)%>')" value="Voltar" />
    </p>
   </td>
  </tr>
</table>
<%end if%>

<p align="center" class="style2"><strong>Formas de Pagamento Adicionadas</strong>
</p>
<%if EM_DINHEIRO > 0 then%>
					<form name="alterarDinheiro" method="post" action="pag3_forma_pagamento.asp?cod_pedido=<%=criptografar(COD_PEDIDO)%>&fp=d&comando=<%=comando%>">
                    <table  width="100%"  border="1" align="center"  cellpadding="3" cellspacing="3" 
					style="border-collapse:collapse; border-right-color:#CCCCCC">
                      <tr bgcolor="#E4E4E4">
                        <td colspan="2"><div align="center"><strong>Dinheiro</strong></div></td>
                        <td><div align="center"><strong>Alterar</strong></div></td>
                      </tr>
                      <tr <%If comando = "alterar" and fp = "d" then%> bgcolor="#CCCCCC" <%elseif comando = "excluir" and fp = "d" then Response.Write("bgcolor='#F15F62'")%> <%end if%>>
                        <td width="34%"><div align="left"><strong>Total em Dinheiro</strong>:</div></td>
                        <td width="54%"><div align="left"><strong>
						<%If comando = "alterar" and fp = "d" then%>
						<input type="text" name="EM_DINHEIRO_NOVO_ALTERAR" value="<%=EM_DINHEIRO%>" />
						<%else%>						
							<%=FormatCurrency(EM_DINHEIRO)%>
                        <%end if
						TOTAL_GERAL = 0
						TOTAL_GERAL = TOTAL_GERAL + formatNumber(EM_DINHEIRO)%>
                        </strong></div></td>
                        <td width="12%">
						
						<%If comando = "alterar" and fp = "d" then%>
						<input name="Alterar_ALTERAR_dinheiro" onclick="return validaFormDinheiro2()" type="submit" value="Alterar" />
						<%elseif comando = "excluir" and fp = "d" then%>
						<input name="Excluir_EXCLUIR_dinheiro" type="submit" value="Excluir" />
						<%else%>
						<div align="center"><a href="pag3_forma_pagamento.asp?cod_pedido=<%=criptografar(COD_PEDIDO)%>&comando=alterar&fp=d"><img alt="Alterar Produto" src="../gerencial_foto/images/icons/icon_alterar.png" border="0" /></a>&nbsp;<a href="pag3_forma_pagamento.asp?cod_pedido=<%=criptografar(COD_PEDIDO)%>&comando=excluir&fp=d"><img alt="Excluir Produto" src="../gerencial_foto/images/icons/icon_excluir.png" border="0" /></a></div>
						<%end if%>
						</td>
                      </tr>
                    </table>
					</form>
					<br /><%end if%>
					<%
					Dim rsCartao
					
					AbrirConexao()
					
					Set rsCartao = objConexao.Execute("SELECT * FROM TB_PEDIDOS_CARTAO WHERE COD_PEDIDO="&COD_PEDIDO) 
					if Not rsCartao.Eof then
					
					%>
					<form method="post" style="">
					<table  width="100%"  border="1" align="center"  cellpadding="3" cellspacing="3" 
					style="border-collapse:collapse; border-right-color:#CCCCCC">
                    <tr bgcolor="#E4E4E4">

						<td colspan="7"><div align="center"><strong>Cart&atilde;o</strong></div></td>
				      </tr>
					  <tr bgcolor="#D7E6FD">

						<td width="194"><div align="center">Nome Titular  </div></td>
						<td width="83"><div align="center">Parcelas</div></td>
						<td width="109"><div align="center">Cart&atilde;o Utilizado</div></td>
						<td width="91"><div align="center">Sub-Total </div></td>
						<td width="63"><div align="center">Alterar</div></td>
					  </tr>
					  <%
					  TOTAL_CARTAO = 0
					  Dim idParcial
					  idParcial = 0
					  While Not rsCartao.Eof
					  idParcial = formatNumber(rsCartao("COD_PEDIDO_CARTAO"))
					  %>
					  <tr<%If comando = "excluir" and fp = "c" and id = idParcial then%> bgcolor="#F15F62" <%end if%>>
                        <td><div align="left"><%=rsCartao("NOME_TITULAR")%></div></td>
                        <td><div align="center"><%=rsCartao("PARCELAS")%></div></td>
                        <td><div align="center"><%=rsCartao("CARTAO")%></div></td>
                        <td><div align="right"><%=formatCurrency(rsCartao("VALOR_TOTAL"))%>
                        <%
						PARCIAL_CARTAO=formatNumber(rsCartao("VALOR_TOTAL"))
						TOTAL_CARTAO=TOTAL_CARTAO+PARCIAL_CARTAO
						PARCIAL_CARTAO=""						
						%>
                        </div></td>
                        <td><div align="center">
                          <%If comando = "excluir" and fp = "c" and id = idParcial then%>
                          <input name="Excluir_EXCLUIR_cartao" type="submit" value="Excluir" />
                          <%else%>
                          <a href="pag3_forma_pagamento.asp?cod_pedido=<%=criptografar(COD_PEDIDO)%>&comando=excluir&fp=c&id=<%=rsCartao("COD_PEDIDO_CARTAO")%>"> <img alt="Excluir Produto" src="../gerencial_foto/images/icons/icon_excluir.png" border="0" /> </a>
                          <%end if%>
                        </div></td>
                      </tr>
					  <%
					  rsCartao.MoveNext
					  Wend
					  %>
					  <tr>
						<td><div align="left"><strong>Total em Cart&atilde;o:</strong></div></td>
						<td colspan="6"><div align="left"><strong><%=formatCurrency(TOTAL_CARTAO)%></strong></div></td>
					  </tr>
</table>
		</form>
					<%
					end if
					
					rsCartao.Close
					Set rsCartao=Nothing
					
					if TOTAL_CARTAO > 0 then 
						TOTAL_GERAL = TOTAL_GERAL + formatNumber(TOTAL_CARTAO)
					end if  
					  



					'EXIBICAO BOLETO

					Dim rsBoleto
					
					AbrirConexao()
					
					Set rsBoleto = objConexao.Execute("SELECT sac.cod_sacado,sac.nome, sac.cpf, sac.email, max(parcela) as QTD_PARCELAS, sum(valor) as valor  FROM TB_PEDIDOS_BOLETOS INNER JOIN TB_SACADOS sac on sac.cod_sacado = TB_PEDIDOS_BOLETOS.cod_sacado WHERE COD_PEDIDO="&COD_PEDIDO&" GROUP BY sac.cod_sacado, sac.nome, sac.cpf, sac.email" )
					if Not rsBoleto.Eof then
					
					%>
					<br>
					<form method="post" style="">
					<table  width="100%"  border="1" align="center"  cellpadding="3" cellspacing="3" 
					style="border-collapse:collapse; border-right-color:#CCCCCC">
                    <tr bgcolor="#E4E4E4">

						<td colspan="7"><div align="center"><strong>Boleto</strong></div></td>
				      </tr>
					  <tr bgcolor="#D7E6FD">

						<td width="194"><div align="center">Titular  </div></td>
						<td width="83"><div align="center">Parcelas</div></td>
						<td width="91"><div align="center">Sub-Total</div></td>
						<td width="63"><div align="center">Alterar</div></td>
					  </tr>
					  <%
					  TOTAL_CARTAO = 0
					  idParcial = 0
					  While Not rsBoleto.Eof
					  idParcial = formatNumber(rsBoleto("cod_sacado"))
					  %>
					  <tr<%If comando = "excluir" and fp = "b" and id = idParcial then%> bgcolor="#F15F62" <%end if%>>
                        <td><div align="left"><%=rsBoleto("nome")%> 
							
							<br>CPF: <%=mascaraCPF(rsBoleto("cpf"))&"<br>E-mail: "&rsBoleto("email")%>
                        </div></td>
                        <td><div align="center"><%=rsBoleto("QTD_PARCELAS")%></div></td>
                        <td><div align="right"><%=formatCurrency(rsBoleto("valor"))%>
                        <%

						TOTAL_BOLETO=TOTAL_BOLETO+cdbl(rsBoleto("valor"))

						%>
                        </div></td>
                        <td><div align="center">
                          <%If comando = "excluir" and fp = "b" and id = idParcial then%>
                          <input name="Excluir_EXCLUIR_boleto" type="submit" value="Excluir" />
                          <%else%>
                          <a href="pag3_forma_pagamento.asp?cod_pedido=<%=criptografar(COD_PEDIDO)%>&comando=excluir&fp=b&id=<%=rsBoleto("cod_sacado")%>"> <img alt="Excluir Produto" src="../gerencial_foto/images/icons/icon_excluir.png" border="0" /> </a>
                          <%end if%>
                        </div></td>
                      </tr>
					  <%
					  rsBoleto.MoveNext
					  Wend
					  %>
					  <tr>
						<td><div align="left"><strong>Total em Boletoo:</strong></div></td>
						<td colspan="6"><div align="left"><strong><%=formatCurrency(TOTAL_BOLETO)%></strong></div></td>
					  </tr>
</table>
		</form>
					<%
					end if
					
					rsBoleto.Close
					Set rsCartao=Nothing
					
					if TOTAL_CARTAO > 0 then 
						TOTAL_GERAL = TOTAL_GERAL + formatNumber(TOTAL_CARTAO)
					end if  






					Dim rsCheque
					
										
					Set rsCheque = objConexao.Execute("SELECT * FROM TB_PEDIDOS_CHEQUE WHERE COD_PEDIDO="&COD_PEDIDO&" ORDER BY NOME, NUMERO_CHEQUE") 
					
					if Not rsCheque.Eof then
					
					%>
					<p align="center">&nbsp;</p>
					<form method="post">
					<table  width="100%"  border="1" align="center"  cellpadding="3" cellspacing="3" 
					style="border-collapse:collapse; border-right-color:#CCCCCC">
                      <tr bgcolor="#E4E4E4">
                        <td colspan="6"><div align="center"><strong>Cheque</strong></div>                          <div align="center"></div>                          <div align="center"></div>                          <div align="center"></div>                          <div align="center"></div>                          <div align="center"></div></td>
                      </tr>
                      <tr bgcolor="#D7E6FD">
                        <td width="29%"><div align="center">Nome Titular </div></td>
                        <td width="14%"><div align="center">N&ordm; Cheque </div></td>
                        <td width="16%"><div align="center">C. Corrente </div></td>
                        <td width="14%"><div align="center">Bom Para</div></td>
                        <td width="15%"><div align="center">Sub-Total</div></td>
                        <td width="12%"><div align="center">Alterar</div></td>
                      </tr>
                      <%
					  TOTAL_CHEQUE = 0
					  Dim idParcial2
					  idParcial2 = 0
					  While Not rsCheque.Eof
					  idParcial2 = formatNumber(rsCheque("COD_PEDIDO_CHEQUE"))
					  %>
                      <tr<%If comando = "excluir" and fp = "ch" and id = idParcial2 then%> bgcolor="#F15F62" <%end if%>>
                        <td><div align="left"><%=rsCheque("NOME")%></div></td>
                        <td><div align="center"><%=rsCheque("NUMERO_CHEQUE")%></div></td>
                        <td><div align="center"><%=rsCheque("CONTA_CORRENTE")%></div></td>
                        <td><div align="center"><%=rsCheque("BOM_PARA")%></div></td>
                        <td><div align="right"><%=FormatCurrency(rsCheque("VALOR"))%><%
						PARCIAL_CHEQUE = formatNumber(rsCheque("VALOR"))
						TOTAL_CHEQUE=TOTAL_CHEQUE+formatNumber(PARCIAL_CHEQUE)
						PARCIAL_CHEQUE = ""
						%></div></td>
                        <td><div align="center"><%If comando = "excluir" and fp = "ch" and id = idParcial2 then%><input name="Excluir_EXCLUIR_cheque" type="submit" value="Excluir" /><%else%><a href="pag3_forma_pagamento.asp?cod_pedido=<%=criptografar(COD_PEDIDO)%>&comando=excluir&fp=ch&id=<%=rsCheque("COD_PEDIDO_CHEQUE")%>">
							<img alt="Excluir Produto" src="../gerencial_foto/images/icons/icon_excluir.png" border="0" />						</a>
						<%end if%>
						
						</div></td>
                      </tr>
                      <%
					  rsCheque.MoveNext
					  Wend
					  
					  %>
                      <tr>
                        <td colspan="2"><div align="left"><strong>Total em Cheque:</strong></div></td>
                        <td colspan="3"><div align="left"><strong><%=formatCurrency(TOTAL_CHEQUE)%></strong></div></td>
                        <td>&nbsp;</td>
                      </tr>
                    </table>
				</form>
					<%
					  rsCheque.Close
					  Set rsCheque = Nothing
					  end if
					  
					if TOTAL_CHEQUE > 0 then 
					TOTAL_GERAL = TOTAL_GERAL + formatNumber(TOTAL_CHEQUE)
					end if

					if Len(TOTAL_GERAL) < 1 then
					Response.Write("Não há lançamentos de pagamento!")
					end if
					
					%>
					
					<p align="right" class="style3">
                    <%IF int(PEDIDO_EXTRA) = 2 Then%>                    
<table style="border-top:#CCCCCC solid 1px; border-bottom:#666666 double 3px; padding:3px" width="100%" border="0" cellspacing="3" cellpadding="3">
                      <tr>
                        <td width="10%">&nbsp;</td>
                        <td width="53%"><div align="right"><a href="parte2_inclusao_produtos_agregados.asp?cod_pedido=<%=criptografar(COD_PEDIDO)%>">Alterar produtos</a>&nbsp; <span class="style3">Total lan&ccedil;ado em produtos:</span> </div></td>
                        <td width="37%"><div align="left"><span class="style5">
                        <%
						Dim rsProdutosTotal, QTD_EM_PRODUTOS, XTOTAL_AGREGADOS, XTOTAL_ALBUNS, XTOTAL_PRODUTOS_A_PARTE, XTOTAL_DESCONTO
						AbrirConexao()
						
						QTD_EM_PRODUTOS = 0
						XTOTAL_AGREGADOS = 0
						XTOTAL_ALBUNS = 0
						XTOTAL_PRODUTOS_A_PARTE = 0
						XTOTAL_DESCONTO = 0

							'VW_PEDIDOS_PRODUTOS_TOTAL_AGREGADOS
							Set rsProdutosTotal = objConexao.Execute("SELECT * FROM VW_PEDIDOS_PRODUTOS_TOTAL_AGREGADOS WHERE COD_PEDIDO="&COD_PEDIDO)
							if not rsProdutosTotal.Eof Then
								XTOTAL_AGREGADOS = formatNumber(0&rsProdutosTotal("XTOTAL_AGREGADOS"))/1
							End If
							rsProdutosTotal.Close()
							Set rsProdutosTotal = Nothing
							
							'VW_PEDIDOS_PRODUTOS_TOTAL_ALBUNS
							Set rsProdutosTotal = objConexao.Execute("SELECT * FROM VW_PEDIDOS_PRODUTOS_TOTAL_ALBUNS WHERE COD_PEDIDO="&COD_PEDIDO)
							if not rsProdutosTotal.Eof Then
								XTOTAL_ALBUNS = formatNumber(0&rsProdutosTotal("XTOTAL_ALBUNS"))/1
							End If
							rsProdutosTotal.Close()
							Set rsProdutosTotal = Nothing
							
							'VW_PEDIDOS_PRODUTOS_TOTAL_PRODUTOS_A_PARTE
							Set rsProdutosTotal = objConexao.Execute("SELECT * FROM VW_PEDIDOS_PRODUTOS_TOTAL_PRODUTOS_A_PARTE WHERE COD_PEDIDO="&COD_PEDIDO)
							if not rsProdutosTotal.Eof Then
								XTOTAL_PRODUTOS_A_PARTE = formatNumber(0&rsProdutosTotal("XTOTAL_PRODUTOS_A_PARTE"))/1
							End If
							rsProdutosTotal.Close()
							Set rsProdutosTotal = Nothing

							'BUSCAMOS DESCONTOS'
							Set rsProdutosTotal = objConexao.Execute("select SUM(valor_total_com_desconto) as valor_total_com_desconto from(SELECT SUM(faturado * (valor_un-(valor_un * (1-(ifnull(aliquota_desconto_foto,0)/100))))) as valor_total_com_desconto FROM TB_FICHAS_IDENTIFICACAO WHERE COD_FORMANDO in (SELECT cod_formando FROM TB_PEDIDOS_FORMANDOS WHERE cod_pedido =  "&cod_pedido&") union all SELECT SUM(quantidade * (valor_un-(valor_un * (1-(ifnull(aliquota,0)/100))))) as valor_total_com_desconto  FROM TB_PEDIDOS_PRODUTOS WHERE COD_PEDIDO = "&cod_pedido&") as total_desconto")
							if not rsProdutosTotal.Eof Then
								XTOTAL_DESCONTO = formatNumber(0&rsProdutosTotal(0))/1
							End If
							rsProdutosTotal.Close()
							Set rsProdutosTotal = Nothing

							QTD_EM_PRODUTOS = formatCurrency(XTOTAL_AGREGADOS + XTOTAL_ALBUNS + XTOTAL_PRODUTOS_A_PARTE - XTOTAL_DESCONTO )
						%>
                        <%=QTD_EM_PRODUTOS%>
                        <% if XTOTAL_DESCONTO > 0 then %>
                        	<span style='font-size:12px;'>
                        		(-R$<%=arrumanumero(XTOTAL_DESCONTO,0,2)%> desc)
                        	</span>
                        <% end if %>
                        </span></div></td>
                      </tr>
                      <tr>
                        <td>&nbsp;</td>
                        <td><div align="right" class="style3">Total lan&ccedil;ado em forma de pagamento:</div></td>
                        <%
				AbrirConexao()	
						
							'Dinheiro / Cartão
							PAGAMENTO_EM_DINHEIRO = 0
							XTOTAL_CARTAO = 0
							XTOTAL_CHEQUE = 0
							
							Set rsVALOR_TOTAL = objConexao.Execute("SELECT * FROM VW_PEDIDOS_TOTAL_RECEBIDO WHERE COD_PEDIDO = "&COD_PEDIDO&" LIMIT 1")
							
								If not rsVALOR_TOTAL.Eof Then
									
									PAGAMENTO_EM_DINHEIRO = formatNumber(0&rsVALOR_TOTAL("PAGAMENTO_EM_DINHEIRO"))						
									XTOTAL_CARTAO = formatNumber(0&rsVALOR_TOTAL("XTOTAL_CARTAO"))
									XTOTAL_CHEQUE = formatNumber(0&rsVALOR_TOTAL("XTOTAL_CHEQUE"))
									XTOTAL_BOLETO = formatNumber(0&rsVALOR_TOTAL("XTOTAL_BOLETO"))
								End IF
								
							rsVALOR_TOTAL.Close()
							Set rsVALOR_TOTAL = Nothing
							
								
						
						VALOR_TOTAL = (PAGAMENTO_EM_DINHEIRO/1 + XTOTAL_CHEQUE/1 +  XTOTAL_CARTAO/1 + XTOTAL_BOLETO/1)
						
						'//Fim total arrecadado
						%>
						<td><div align="left"><span class="style5"><%=formatCurrency(VALOR_TOTAL)%></span></div></td>
                      </tr>
					  <%
						'Crédito de formando, quando há algum saldo residual por algum motivo vindo da formatura.
						
						Dim TOTAL_CREDITO
						TOTAL_CREDITO = 0
						
						sql =	" SELECT SUM(IFNULL(TB_FICHAS_IDENTIFICACAO.CREDITO_EM_VALOR,0)) AS TOTAL_CREDITO "&_
								" FROM TB_PEDIDOS_FORMANDOS INNER JOIN TB_FICHAS_IDENTIFICACAO ON "&_
								" TB_PEDIDOS_FORMANDOS.COD_FORMANDO =  "&_
								" TB_FICHAS_IDENTIFICACAO.COD_FORMANDO WHERE  "&_
								" TB_PEDIDOS_FORMANDOS.COD_PEDIDO = "&COD_PEDIDO&" GROUP BY TB_PEDIDOS_FORMANDOS.COD_PEDIDO"
						
						Set rsCredito = objConexao.Execute(sql) 
										
										If not rsCredito.Eof Then
											TOTAL_CREDITO = formatNumber(0&rsCredito("TOTAL_CREDITO"))
										End If
										
						rsCredito.Close
						Set rsCredito = Nothing
					  
					  'SOMA DE QUALQUER FORMA E ALTERA O VALOR TOTAL (DEFAULT CRÉDITO = "0")
					  VALOR_TOTAL = (VALOR_TOTAL + TOTAL_CREDITO)/1
					  
					  If TOTAL_CREDITO > 0 Then %>
                      <tr>
                        <td>&nbsp;</td>
                        <td><div align="right"><strong class="style3">Total em Cr&eacute;dito da Formatura:</strong></div></td>
                        <td><div align="left"><span class="style5"><%=formatCurrency(TOTAL_CREDITO)%></span></div></td>
                      </tr>
                      <tr bgcolor="#E6E6E6">
                        <td colspan="2"><div align="right"><strong class="style3">Total em Pagamento + Cr&eacute;dito:</strong></div></td>
                        <td><div align="left"><span class="style5"><%=formatCurrency(VALOR_TOTAL)%></span></div></td>
                      </tr>
					  <%
					  End If
					  FecharConexao()
					  %>
                    </table>

                    <%

                    'ELSE PEDIDO_EXTRA = 2
                    Else%>
                    <table style="border-top:#CCCCCC solid 1px; border-bottom:#666666 double 3px; padding:3px" width="100%" border="0" cellspacing="3" cellpadding="3">
                      <tr>
                        <td width="24%">&nbsp;</td>
                        <td width="53%"><div align="right"><a href="parte2_inclusao_produtos_agregados_extra.asp?cod_pedido=<%=criptografar(COD_PEDIDO)%>">Alterar produtos</a>&nbsp; <span class="style3">Total lan&ccedil;ado em produtos:</span> </div></td>

                        <td width="23%"><div align="left"><span class="style5">
                        <%
						AbrirConexao()
						
						QTD_EM_PRODUTOS = 0
						
							Set rsProdutosTotal = objConexao.Execute("SELECT * FROM VW_PEDIDOS_PRODUTOS_TOTAL_PRODUTOS WHERE COD_PEDIDO="&COD_PEDIDO)
							
								if not rsProdutosTotal.Eof Then
									
									XTOTAL_PRODUTOS_A_PARTE = formatNumber(0&rsProdutosTotal("XTOTAL_PRODUTOS_A_PARTE"))/1
									
									QTD_EM_PRODUTOS = formatCurrency(XTOTAL_PRODUTOS_A_PARTE)
									
								Else
									
									QTD_EM_PRODUTOS = 0
									
								End If
							rsProdutosTotal.Close()
							Set rsProdutosTotal = Nothing

							set rsProdutosTotal = objConexao.Execute("select SUM(valor_total_com_desconto) as valor_total_com_desconto from(SELECT CASE WHEN "&PEDIDO_EXTRA&" = 2 THEN SUM(faturado * (valor_un-(valor_un * (1-(ifnull(aliquota_desconto_foto,0)/100))))) ELSE '0' END as valor_total_com_desconto FROM TB_FICHAS_IDENTIFICACAO WHERE COD_FORMANDO in (SELECT cod_formando FROM TB_PEDIDOS_FORMANDOS WHERE cod_pedido =  "&cod_pedido&") union all SELECT SUM(quantidade * (valor_un-(valor_un * (1-(ifnull(aliquota,0)/100))))) as valor_total_com_desconto  FROM TB_PEDIDOS_PRODUTOS WHERE COD_PEDIDO = "&cod_pedido&") as total_desconto")
							if not rsProdutosTotal.Eof Then
								XTOTAL_DESCONTO = formatNumber(0&rsProdutosTotal(0))/1
							End If
							rsProdutosTotal.Close()
							Set rsProdutosTotal = Nothing
							
						FecharConexao()
						%>
                        <%=formatCurrency(QTD_EM_PRODUTOS - XTOTAL_DESCONTO)%>
                        </span></div></td>
                      </tr>
                      <tr>
                        <td>&nbsp;</td>
                        <td><div align="right" class="style3">Total lan&ccedil;ado em forma de pagamento:</div></td>
                        
						<%			
						AbrirConexao()
						
							Set rsVALOR_TOTAL = objConexao.Execute("SELECT PAGAMENTO_EM_DINHEIRO, XTOTAL_CHEQUE, XTOTAL_CARTAO FROM VW_PEDIDOS_TOTAL_RECEBIDO WHERE COD_PEDIDO = "&COD_PEDIDO&" LIMIT 1")
							
								If not rsVALOR_TOTAL.Eof Then
									
									PAGAMENTO_EM_DINHEIRO = formatNumber(0&rsVALOR_TOTAL("PAGAMENTO_EM_DINHEIRO"))
									XTOTAL_CHEQUE = formatNumber(0&rsVALOR_TOTAL("XTOTAL_CHEQUE"))
									XTOTAL_CARTAO = formatNumber(0&rsVALOR_TOTAL("XTOTAL_CARTAO"))
									VALOR_TOTAL = (PAGAMENTO_EM_DINHEIRO/1 + XTOTAL_CHEQUE/1 +  XTOTAL_CARTAO/1)

								
								End IF
								
							rsVALOR_TOTAL.Close
							Set rsVALOR_TOTAL = Nothing
					
							FecharConexao()
						%>
						<td><div align="left"><span class="style5"><%=formatCurrency(VALOR_TOTAL)%></span></div></td>
                      </tr>
                    </table>
                    <%End If%>
		<br />
</p>
					
	<%If int(PEDIDO_EXTRA) = 1 and int(VALOR_TOTAL) <= 0 Then%>
		 <input type="button" onclick="alert('Antes de continuar informe a forma de pagamento!')" name="aaa" value="Avan&ccedil;ar" />              
	<%Else%>
      	<input type="button" onclick="mClk('','parte4_conclusao.asp?cod_pedido=<%=criptografar(COD_PEDIDO)%>')" name="aaa" value="Avan&ccedil;ar" />   
    <%End If%>
					
					<br /><br />
                    <%else%>					
<p align="center">
  <%
  If Request.Form("ADD_FORMA_PAG_BOT") = "Adicionar" And Request.Form("ADD_FORMA_PAGAMENTO") = "Dinheiro" then%>
  <span class="style2">Forma de Pagamento: Dinheiro</span>
<div id="linha_preta" style="padding-top:10px"></div>
		<form method="post" name="addDinheiro" action="pag3_forma_pagamento.asp?cod_pedido=<%=criptografar(COD_PEDIDO)%>">	
		<table width="358" border="0" cellspacing="3" cellpadding="3">
  <tr>
    <td width="36">Valor</td>
    <td width="149">
      <input type="text" name="EM_DINHEIRO_NOVO" /></td>
    <td width="285"><label>
      <input type="submit" name="EM_DINHEIRO_NOVO_GRAVAR" onclick="return validaFormDinheiro()" value="Gravar" />
      &nbsp; <span style="padding-top:10px">
      <input name="button3" type="button" onclick="history.go(-1)" value="Voltar" />
      </span>
    </label></td>
  </tr>
</table>
		</form>
<%end if%>			
			
</p>
<%end if%>
</div></td>
</tr>
</table>
</body>
</html>
