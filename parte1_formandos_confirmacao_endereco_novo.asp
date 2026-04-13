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

	

  %>
  <table width="98%" border="1" align="center" 	cellpadding="5" style="border-collapse:collapse">
<tr bgcolor="whitesmoke">
    <td width="100%"><div align="center" class="style3">
      <div align="left"><%=rs("NOME_FORMANDO")%></div>
    </div></td>
    </tr>
<tr bgcolor="whitesmoke">
  <td>
  <%
  Set rs18 = objConexao.Execute("SELECT * FROM TB_FICHAS_IDENTIFICACAO_ENDERECO_FORMANDO WHERE COD_FORMANDO="&rs("COD_FORMANDO")&" ORDER BY DATA_CADASTRO DESC LIMIT 1")
  %>
  <table width="100%" border="0" cellspacing="2" cellpadding="2">
    <tr>
      <td width="18%"><div align="left"><strong>Endere&ccedil;o:</strong></div></td>
      <td width="82%"><div align="left">
        <input style="width:450px" value="<%=rs18("ENDERECO")%>" name="ENDERECO_<%=rs("COD_FORMANDO")%>" type="text" />
      </div></td>
    </tr>
    
    <tr>
      <td><div align="left"><strong>Bairro:</strong></div></td>
      <td><div align="left">
        <input style="width:450px" value="<%=rs18("BAIRRO")%>" name="BAIRRO_<%=rs("COD_FORMANDO")%>" type="text" />
      </div></td>
    </tr>
    <tr>
      <td><div align="left"><strong>CEP:</strong></div></td>
      <td><div align="left">
        <input style="width:450px" value="<%=rs18("CEP")%>" name="CEP_<%=rs("COD_FORMANDO")%>" type="text" />
      </div></td>
    </tr>
    <tr>
      <td><div align="left"><strong>Cidade:</strong></div></td>
      <td><div align="left">
        <input style="width:450px" value="<%=rs18("CIDADE")%>" name="CIDADE_<%=rs("COD_FORMANDO")%>" type="text" />
      </div></td>
    </tr>
    <tr>
      <td><div align="left"><strong>Estado:</strong></div></td>
      <td><div align="left">
        <select id="ESTADO" name="ESTADO_<%=rs("COD_FORMANDO")%>">
          <option <%If rs18("ESTADO") = "AC" Then%> selected="selected"<%End IF%>  value="AC">Acre</option>
          <option <%If rs18("ESTADO") = "AL" Then%> selected="selected"<%End IF%>  value="AL">Alagoas</option>
          <option <%If rs18("ESTADO") = "AP" Then%> selected="selected"<%End IF%>  value="AP">Amap&aacute;</option>
          <option <%If rs18("ESTADO") = "AM" Then%> selected="selected"<%End IF%>  value="AM">Amazonas</option>
          <option <%If rs18("ESTADO") = "BA" Then%> selected="selected"<%End IF%>  value="BA">Bahia</option>
          <option <%If rs18("ESTADO") = "CE" Then%> selected="selected"<%End IF%>  value="CE">Cear&aacute;</option>
          <option <%If rs18("ESTADO") = "DF" Then%> selected="selected"<%End IF%>  value="DF">Distrito Federal</option>
          <option <%If rs18("ESTADO") = "ES" Then%> selected="selected"<%End IF%>  value="ES">Esp&iacute;rito Santo</option>
          <option <%If rs18("ESTADO") = "GO" Then%> selected="selected"<%End IF%>  value="GO">Goi&aacute;s</option>
          <option <%If rs18("ESTADO") = "MA" Then%> selected="selected"<%End IF%>  value="MA">Maranh&atilde;o</option>
          <option <%If rs18("ESTADO") = "MT" Then%> selected="selected"<%End IF%>  value="MT">Mato Grosso</option>
          <option <%If rs18("ESTADO") = "MS" Then%> selected="selected"<%End IF%>  value="MS">Mato Grosso do Sul</option>
          <option <%If rs18("ESTADO") = "MG" Then%> selected="selected"<%End IF%>  value="MG">Minas Gerais</option>
          <option <%If rs18("ESTADO") = "PB" Then%> selected="selected"<%End IF%>  value="PB">Para&iacute;ba</option>
          <option <%If rs18("ESTADO") = "PR" Then%> selected="selected"<%End IF%>  value="PR">Paran&aacute;</option>
          <option <%If rs18("ESTADO") = "PA" Then%> selected="selected"<%End IF%>  value="PA">Par&aacute;</option>
          <option <%If rs18("ESTADO") = "PE" Then%> selected="selected"<%End IF%>  value="PE">Pernambuco</option>
          <option <%If rs18("ESTADO") = "PI" Then%> selected="selected"<%End IF%>  value="PI">Piau&iacute;</option>
          <option <%If rs18("ESTADO") = "RJ" Then%> selected="selected"<%End IF%>  value="RJ">Rio de Janeiro</option>
          <option <%If rs18("ESTADO") = "RN" Then%> selected="selected"<%End IF%>  value="RN">Rio Grande do Norte</option>
          <option <%If rs18("ESTADO") = "RS" Then%> selected="selected"<%End IF%>  value="RS">Rio Grande do   Sul</option>
          <option <%If rs18("ESTADO") = "RO" Then%> selected="selected"<%End IF%>  value="RO">Rond&ocirc;nia</option>
          <option <%If rs18("ESTADO") = "RR" Then%> selected="selected"<%End IF%>  value="RR">Roraima</option>
          <option <%If rs18("ESTADO") = "SC" Then%> selected="selected"<%End IF%>  value="SC">Santa Catarina</option>
          <option <%If rs18("ESTADO") = "SP" Then%> selected="selected"<%End IF%>  value="SP">S&atilde;o Paulo</option>
          <option <%If rs18("ESTADO") = "SE" Then%> selected="selected"<%End IF%>  value="SE">Sergipe</option>
          <option <%If rs18("ESTADO") = "TO" Then%> selected="selected"<%End IF%>  value="TO">Tocantins</option>
        </select>
      </div></td>
    </tr>
    
    <tr>
      <td><div align="left"><strong>Fone Residencial:</strong></div></td>
      <td><div align="left">
        <input style="width:450px" value="<%=rs18("FONE_RES")%>" name="FONE_RES_<%=rs("COD_FORMANDO")%>" type="text" />
      </div></td>
    </tr>
    <tr>
      <td><div align="left"><strong>Fone Celular:</strong></div></td>
      <td><div align="left">
        <input style="width:450px" value="<%=rs18("FONE_CEL")%>" name="FONE_CEL_<%=rs("COD_FORMANDO")%>" type="text" />
      </div></td>
    </tr>
  </table>
  <%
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
  FecharConexao()
  %>
  <input name="COD_PEDIDO" type="hidden" value="<%=Request.QueryString("COD_PEDIDO")%>" />

  <p align="center" style="margin:0px">
  <input name="btnAvancar" type="submit" id="btnAvancar" value="Avançar" />
  </p>

  </p>
</div>
</form>
</td>
</tr>
</table>
<!-- #include file="rodape.asp" -->
</body>
</html>