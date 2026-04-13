<!-- #include virtual="gerencial_foto/includes/xqrtopqqetyynmkgfdconexao.asp" -->
<%
'ALTERAR O CÓD DO VENDEDOR PARA SESSÃO!!!!!!!!!!!!!!!!!!!!!!!! 2 LUGARES DIFERENTES
Dim COD_VENDEDOR, COD_PEDIDO, PEDIDO_EXTRA
COD_VENDEDOR = Session("COD_VENDEDOR")
COD_PEDIDO = criptografar(Request.QueryString("cod_pedido"))
COD_PEDIDO = Replace(COD_PEDIDO,".","")
COD_PEDIDO = Replace(COD_PEDIDO,",","")

If Session("COD_VENDEDOR") = Empty Then
Response.Redirect("http://stillos.net/loja")
End if

'Verifica se o pedido não está finalizado
AbrirConexao()

Dim rsPedido

	Set rsPedido = objConexao.Execute("SELECT FINALIZA_VENDEDOR, PEDIDO_EXTRA FROM TB_PEDIDOS WHERE COD_PEDIDO="&COD_PEDIDO)
	
		If not rsPedido.Eof then
			If rsPedido("FINALIZA_VENDEDOR") = 1 Then
				Session.Abandon()
				Response.Redirect("index.asp?Pedido_consta_como_finalizado!")
			End If			
			If int(rsPedido("PEDIDO_EXTRA")) = 1 Then
				Session.Abandon()
				Response.Redirect("index.asp?msg=Pedido Normal/Extra incorreto!")
			End If
			
		Else
			Session.Abandon()
			Response.Redirect("index.asp?Pedido_nao_encontrado!"&COD_PEDIDO)
			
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
<link type="text/css" rel="stylesheet" href="css/principal.css" media="screen"></link>
<title>Loja Virtual - Stillo's Produções e Eventos</title>
<noscript>
  <meta http-equiv="Refresh" content="1;url=http://www.stillos.net/gerencial_foto/noscript.asp">
</noscript>
<style type="text/css">
<!--
.style3 {
	font-size: 13px;
	color: #003366;
	font-weight: bold;
}
-->
</style>
</head>
<script type="text/javascript">

function mascara(o,f){
    v_obj=o
    v_fun=f
    setTimeout("execmascara()",1)
}

function execmascara(){
    v_obj.value=v_fun(v_obj.value)
}

function leech(v){
    v=v.replace(/o/gi,"0")
    v=v.replace(/i/gi,"1")
    v=v.replace(/z/gi,"2")
    v=v.replace(/e/gi,"3")
    v=v.replace(/a/gi,"4")
    v=v.replace(/s/gi,"5")
    v=v.replace(/t/gi,"7")
    return v
}

function soNumeros(v){
    return v.replace(/\D/g,"")
}

function telefone(v){
    v=v.replace(/\D/g,"")
    v=v.replace(/^(\d\d)(\d)/g,"($1) $2") 
    v=v.replace(/(\d{4})(\d)/,"$1-$2")   
    return v
}

function cpf(v){
    v=v.replace(/\D/g,"")                   
    v=v.replace(/(\d{3})(\d)/,"$1.$2")      
    v=v.replace(/(\d{3})(\d)/,"$1.$2")      
                                            
    v=v.replace(/(\d{3})(\d{1,2})$/,"$1-$2")
    return v
}

function cep(v){
    v.replace(/\D/g,"")               
    v=v.replace(/^(\d{5})(\d)/,"$1-$2") 
    return v
}

function cnpj(v){
    v=v.replace(/\D/g,"")                           
    v=v.replace(/^(\d{2})(\d)/,"$1.$2")             
    v=v.replace(/^(\d{2})\.(\d{3})(\d)/,"$1.$2.$3") 
    v=v.replace(/\.(\d{3})(\d)/,".$1/$2")         
    v=v.replace(/(\d{4})(\d)/,"$1-$2")              
    return v
}

function confirma() {		
	d = document.produtos
	<%
	AbrirConexao()
	Dim rsJav
	
	Set rsJav = objConexao.Execute("SELECT COD_FORMANDO FROM TB_PEDIDOS_FORMANDOS WHERE COD_PEDIDO="&COD_PEDIDO)
	
	While not rsJav.Eof%>
	
	if (d.QTD_FATURADA_<%=rsJav("COD_FORMANDO")%>.value == ""){
		alert("Digite a quantidade faturada!\n* Caso não tiver digite 0 (zero).");
		d.QTD_FATURADA_<%=rsJav("COD_FORMANDO")%>.focus();
		return false;
	}
	
	if (d.VALOR_UNITARIO_<%=rsJav("COD_FORMANDO")%>.value == ""){
		
		alert("Digite o valor unitário vendido!\n* Caso não tiver digite 0 (zero).");
		d.VALOR_UNITARIO_<%=rsJav("COD_FORMANDO")%>.focus();
		return false;
	} else{
		if(d.QTD_FATURADA_<%=rsJav("COD_FORMANDO")%>.value !== "" && d.VALOR_UNITARIO_<%=rsJav("COD_FORMANDO")%>.value == 0){
			
			if(d.INICIAL_<%=rsJav("COD_FORMANDO")%>.value == d.QTD_RETIRADA_<%=rsJav("COD_FORMANDO")%>.value){	
				alert("Atenção!\nNão é possível continuar, pois a quantidade inicial é igual a quantidade\nfaturada, desta forma o álbum inteiro seria descartado, corriga antes de continuar.");
				return false;
			}
				
		}
		else if (d.QTD_FATURADA_<%=rsJav("COD_FORMANDO")%>.value/1 > 0 && d.VALOR_UNITARIO_<%=rsJav("COD_FORMANDO")%>.value == 0 ){
				alert("Atenção!\nO campo valor unitário só aceita zero quando a Qtd. Faturada é igual a 0 (zero)."); 
				d.QTD_FATURADA_<%=rsJav("COD_FORMANDO")%>.focus();
				return false;
				
		}	
	}
	
	if (d.QTD_FATURADA_<%=rsJav("COD_FORMANDO")%>.value/1 == 0 && d.VALOR_UNITARIO_<%=rsJav("COD_FORMANDO")%>.value > 0 ){
		alert("Atenção!\nVocê informou que não há fotos faturadas, mas informou o valor da foto, por gentileza corriga!"); 
		d.VALOR_UNITARIO_<%=rsJav("COD_FORMANDO")%>.focus();
		return false;
				
	}
	
	<%rsJav.MoveNext()
	Wend
	
	rsJav.Close()
	Set rsJav = Nothing
	FecharConexao()
	%>
	
	if(YNconfirm("Você não poderá voltar esta etapa, tem certeza que deseja avançar?")){
			document.produtos.submit();
			return true;
	}else{
			return false;
	}
}

</script>
	<!--
VB Confirm SIM/NÃO
-->

<script language="javascript" type="text/javascript">
function YNconfirm(txt){
return typeof(suporteVBscript)=="undefined"?confirm(txt):VBconfirm(txt)==6
}

function qtdRetiraFocus(CAMPO,TIPO){
	
	if (TIPO == 1){
		//Qtd Retirada
		alert('Atenção!\nA quantidade retirada é igual a \"Qtd. Inicial - (Qtd. Brinde + Qtd.Faturada)\"\nnão é possível alterar manualmente este valor!')
	}
	else if (TIPO == 2){
		//Qtd Brinde
		alert('Atenção!\nA quantidade inicial é préviamente determinada, caso o valor estiver incorreto entre em contato com o Depto. Fotográfico.')
	}
	else if (TIPO == 3){
		//Qtd Brinde
		alert('Atenção!\nA quantidade do brinde é préviamente determinada, caso o valor estiver incorreto entre em contato com o Depto. Fotográfico.')
	}
	
CAMPO.blur();

}

function qtdRetirada(qtd_inicial, qtd_brinde, qtd_faturada, COD_FORMANDO){
	d = document.produtos;
	qtd_brinde +=qtd_faturada/1;
	var valorRetirada = (qtd_inicial/1) - (qtd_brinde/1)

	if (valorRetirada < 0) {
		alert('Atenção não lance cópias aqui, somente o que foi vendido do álbum.');
		d["QTD_FATURADA_"+COD_FORMANDO].value = "";
		d["QTD_FATURADA_"+COD_FORMANDO].focus();
	}
	else{
		d["QTD_RETIRADA_"+COD_FORMANDO].value = valorRetirada;
	}
	
	
}
</script>



<script language="vbscript">
suporteVBscript=1
function VBconfirm(mensagem)

 VBconfirm=msgbox(mensagem,vbyesno)
end function

</script>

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
  <p align="center" style="padding-top:5px;"><span class="style2">Lan&ccedil;amento de Produtos Vendidos - &Aacute;lbuns e Produtos Agregados</span> </p>
  <table style="border:dashed #ccc 1px; background-color:#FDF4D5" width="98%" border="0" cellspacing="0" cellpadding="5">
    <tr>
      <td><div align="left"><strong>Instru&ccedil;&otilde;es para o lan&ccedil;amento de produtos:</strong><br />
        1&ordm; Lan&ccedil;amento dos &aacute;lbuns dos formandos<br />
        2&ordm; Lan&ccedil;amento de produtos extras (C&oacute;pias, DVD, Trio, entre outros)</div></td>
    </tr>
  </table>
  <p align="left">
  
  <form name="produtos" action="parte2_inclusao_album_processar.asp" onsubmit="return confirma()" method="post">
  <%
  '1) Seleciona os códigos dos formandos do pedido
  '2) Seleciona os dados inseridos nas fichas
  AbrirConexao()
  
  Dim sql, rs
  
  sql = "SELECT TB_FICHAS_IDENTIFICACAO.COD_PRODUCAO, TB_FICHAS_IDENTIFICACAO.ALBUM, TB_FICHAS_IDENTIFICACAO.INICIAL, TB_FICHAS_IDENTIFICACAO.BRINDE, "&_
		"TB_FICHAS_IDENTIFICACAO.PRODUTO_AGREGADO, TB_FICHAS_IDENTIFICACAO.NOME_FORMANDO, TB_FICHAS_IDENTIFICACAO.COMISSAO, "&_
		"TB_PEDIDOS_FORMANDOS.COD_FORMANDO "&_
		"FROM TB_FICHAS_IDENTIFICACAO INNER JOIN TB_PEDIDOS_FORMANDOS ON "&_
		"TB_FICHAS_IDENTIFICACAO.COD_FORMANDO = TB_PEDIDOS_FORMANDOS.COD_FORMANDO "&_
		"WHERE TB_PEDIDOS_FORMANDOS.COD_PEDIDO = "&COD_PEDIDO
  		
  Set rs = objConexao.Execute(sql)
	Dim QTD_BRINDE
	
										
		While not rs.Eof
  		QTD_BRINDE = 0
		
		Dim rsProducao
	
	'Consulta a produção desta ficha para verificar qual o código padrão do álbum
	Dim ir_para_frente
	ir_para_frente = 1
	Set rsProducao = objConexao.Execute("SELECT COD_FOTO_PADRAO FROM TB_PRODUCAO WHERE COD_PRODUCAO="&rs("COD_PRODUCAO"))
								If not rsProducao.Eof Then
								
								COD_FOTO_PADRAO = formatNumber(0&rsProducao("COD_FOTO_PADRAO"),0)
								Else
								
								COD_FOTO_PADRAO = 2
								'Response.Redirect("parte1_formandos.asp?msg=ATENÇÃO! Está ficha não foi totalmente cadastrada, por gentileza informe ao Depto. Fotográfico o número do formando "&rs("COD_FORMANDO")&"1 para correção!")
								
								'ir_para_frente = 2
								End If
	rsProducao.Close()
	Set rsProducao = Nothing
  %>
  <table width="98%" border="1" align="center" 	cellpadding="5" style="border-collapse:collapse">
<tr bgcolor="whitesmoke">
    <td colspan="7"><div align="center" class="style3"><%=rs("NOME_FORMANDO")%><%If rs("COMISSAO") = 1 Then %> - Membro de Comissão de Formatura<%end if%></div></td>
    </tr>
<tr bgcolor="whitesmoke"> 
    <td width="12%"><div align="center"><strong>C&oacute;d.  Form. </strong></div></td>
    <td width="11%"><div align="center"><strong>&Aacute;lbum</strong></div></td>
    <td width="17%"><div align="center"><strong>Qtd. Inicial</strong></div></td>
    <td width="15%"><div align="center"><strong>Qtd. Brinde</strong> </div></td>
    <td width="16%"><div align="center"><strong>Qtd. Faturada</strong></div></td>
    <td width="15%"><div align="center"><strong>Qtd. Retirada</strong></div></td>
    <td width="14%"><div align="center"><strong>Valor Unit&aacute;rio </strong></div></td>
</tr>
								<tr>
								<td>
								<div align="center"><%=digito(rs("COD_FORMANDO"))%></div></td>
								<td><div align="center"><%=rs("ALBUM")%></div></td>
								<td><div align="center">
                                <input style="background:#EBEBEB; color:#000000" tabindex="98874" onfocus="qtdRetiraFocus(this,2)" name="INICIAL_<%=rs("COD_FORMANDO")%>" type="text" value="<%=rs("INICIAL")%>" size="3" maxlength="5" />
								   <input name="COD_FOTO_PADRAO_<%=rs("COD_FORMANDO")%>" type="hidden" value="<%=COD_FOTO_PADRAO%>" />
                                </div></td>
								<td><div align="center">
								
								
								
								<%If rs("BRINDE") = 1 and COD_FOTO_PADRAO <> 0 then
									Dim rsBrindes, COD_FOTO_PADRAO
									
																		
									Set rsBrindes = objConexao.Execute("SELECT Sum(QUANTIDADE) as QUANTIDADE FROM "&_
									"TB_FICHAS_IDENTIFICACAO_BRINDES WHERE COD_PRODUTO = '"&COD_FOTO_PADRAO&"' AND COD_FORMANDO = "&rs("COD_FORMANDO"))
									
										If not rsBrindes.Eof Then
											
											
										
											QTD_BRINDE = formatNumber(0&rsBrindes("QUANTIDADE"),0)%>
											
											 <input style="background:#EBEBEB; color:#000000" tabindex="98871" onfocus="qtdRetiraFocus(this,3)" name="QUANTIDADE_BRINDE_<%=rs("COD_FORMANDO")%>" type="text" value="<%=QTD_BRINDE%>" size="3" maxlength="5" />
										<%Else
											'Segurança para quando não encontrar a foto do álbum que o formando teve de brinde
											'As vezes este erro pode ter sido ocasionado por um cadastro de outra foto que não é padrão
											QTD_BRINDE = 0
											Response.Write("Não foi possível encontrar o brinde deste formando, por gentileza entre em contato com o Depto. Fotográfico. ")	%>	
												 <input style="background:#EBEBEB; color:#000000" name="QUANTIDADE_BRINDE_<%=rs("COD_FORMANDO")%>" type="hidden" value="<%=QTD_BRINDE%>" size="3" maxlength="5" />									
	<%									End If
									
									rsBrindes.Close()
									Set rsBrindes = Nothing
								%>
									
								     <%else
								 	QTD_BRINDE = 0
								 %>
								  Não
								   <input style="background:#EBEBEB; color:#000000" name="QUANTIDADE_BRINDE_<%=rs("COD_FORMANDO")%>" type="hidden" value="<%=QTD_BRINDE%>" size="3" maxlength="5" />		
								 <%End If%>
								</div></td>
								<td><div align="center">
								  <input name="QTD_FATURADA_<%=rs("COD_FORMANDO")%>" onblur="qtdRetirada(<%=rs("INICIAL")%>,<%=QTD_BRINDE%>,this.value,<%=rs("COD_FORMANDO")%>)" type="text" size="3" maxlength="3" />
								  </div></td>
									<td><div align="center">
								
						<input tabindex="99999" onfocus="qtdRetiraFocus(this,1)" style="background:#EBEBEB; color:#000000" name="QTD_RETIRADA_<%=rs("COD_FORMANDO")%>" type="text" size="3" maxlength="3" />
									  </div></td>
									<td><div align="center">
									  <input name="VALOR_UNITARIO_<%=rs("COD_FORMANDO")%>" type="text" size="8" maxlength="15" />
									  </div></td>
		  </tr>
</table>
<br />&nbsp;
  <%
  		rs.MoveNext()
		Wend
		
		rs.Close()
		Set rs = Nothing
  FecharConexao()
  %>
  <input name="COD_PEDIDO" type="hidden" value="<%=Request.QueryString("COD_PEDIDO")%>" />

  <p align="center" style="margin:0px"><input name="btnAvancar" type="submit" id="btnAvancar" value="Avan&ccedil;ar" /></p>
  </form>
  </p>
</div>
</td>
</tr>
</table>
<!-- #include file="rodape.asp" -->
</body>
</html>