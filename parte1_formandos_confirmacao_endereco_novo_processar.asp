<!-- #include virtual="gerencial_foto/includes/xqrtopqqetyynmkgfdconexao.asp" -->
<%
Dim COD_VENDEDOR, COD_PEDIDO
COD_VENDEDOR = Session("COD_VENDEDOR")
COD_PEDIDO = criptografar(Request.QueryString("cod_pedido"))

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
<script>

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
	
	if(YNconfirm("Você já finalizou a alteração cadastral?")){
			return true;
	}else {
			return false;
	}
}

</script>
	<!--
VB Confirm SIM/NÃO
-->

<script language="javascript">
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
<form name="formulario" action="parte1_formandos_confirmacao_endereco_novo_processar.asp?cod_pedido=<%=criptografar(COD_PEDIDO)%>" onsubmit="return confirma()" method="post" style="margin:0px">
<div>
  <p align="center" style="padding-top:5px;"><span class="style2">Confirma&ccedil;&atilde;o de Dados Cadastrais</span> </p>
  <span class="style1">Atualize os dados abaixo:</span>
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
  		
  Set rs = objConexao.Execute(sql)
  While not rs.Eof

  Set rs18 = objConexao.Execute("SELECT * FROM TB_FICHAS_IDENTIFICACAO_ENDERECO_FORMANDO WHERE COD_FORMANDO="&rs("COD_FORMANDO")&" ORDER BY DATA_CADASTRO DESC LIMIT 1")
  
  Dim ENDERECO, BAIRRO, CEP, CIDADE, ESTADO, FONE_RES, FONE_CEL
  ENDERECO	= Ucase(Request.Form("ENDERECO_"&rs("COD_FORMANDO")))
  BAIRRO	= Ucase(Request.Form("BAIRRO_"&rs("COD_FORMANDO")))
  CEP		= Request.Form("CEP_"&rs("COD_FORMANDO"))
  CEP		= Replace(CEP,"-","")
  CEP		= Replace(CEP," ","")
  CIDADE	= Ucase(Request.Form("CIDADE_"&rs("COD_FORMANDO")))
  ESTADO	= Request.Form("ESTADO_"&rs("COD_FORMANDO"))
  FONE_RES	= Request.Form("FONE_RES_"&rs("COD_FORMANDO"))
  FONE_CEL	= Request.Form("FONE_CEL_"&rs("COD_FORMANDO"))



  
  sql = "INSERT INTO TB_FICHAS_IDENTIFICACAO_ENDERECO_FORMANDO_TEMPORARIA ("&_
		"COD_PEDIDO ,"&_
		"COD_FORMANDO ,"&_
		"ENDERECO ,"&_
		"CEP ,"&_
		"FONE_RES ,"&_
		"FONE_CEL ,"&_
		"BAIRRO ,"&_
		"CIDADE ,"&_
		"ESTADO "&_
		") "&_
		"VALUES ("&_
		COD_PEDIDO&", "&rs("COD_FORMANDO")&", "&sqlTexto(ENDERECO)&", "&sqlTexto(CEP)&", "&sqlTexto(FONE_RES)&", "&sqlTexto(FONE_CEL)&", "&sqlTexto(BAIRRO)&", "&sqlTexto(CIDADE)&", "&sqlTexto(ESTADO)&")"

		Response.write sql

		objConexao.Execute(sql)
  
  rs18.Close
  Set rs18 = Nothing
  
  %>
<br />&nbsp;
  <%
  		rs.MoveNext()
		Wend
		
		rs.Close()
		Set rs = Nothing
  FecharConexao()
  		Response.Redirect("parte2_inclusao_album.asp?cod_pedido="&criptografar(COD_PEDIDO))	
  %>
  <input name="btnAvancar" type="submit" id="btnAvancar" value="Avançar" />

</form>
</td>
</tr>
</table>
<!-- #include file="rodape.asp" -->
</body>
</html>