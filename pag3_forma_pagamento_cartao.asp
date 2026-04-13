<!-- #include virtual="gerencial_foto/includes/xqrtopqqetyynmkgfdconexao.asp" -->
<%
Dim COD_VENDEDOR, COD_PEDIDO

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

	Set rsPedido = objConexao.Execute("SELECT FINALIZA_VENDEDOR, PAGAMENTO_EM_DINHEIRO FROM TB_PEDIDOS WHERE COD_PEDIDO="&COD_PEDIDO)
	
		If not rsPedido.Eof then
			If rsPedido("FINALIZA_VENDEDOR") = 1 Then
				Session.Abandon()
				Response.Redirect("index.asp")
			End If
			EM_DINHEIRO = formatNumber(0&rsPedido("PAGAMENTO_EM_DINHEIRO"))
		Else
			Session.Abandon()
			Response.Redirect("index.asp")
			
		End If
	
	rsPedido.Close()
	Set rsPedido = Nothing	

FecharConexao()
'--------------------------------------
Dim chave

chave = Request.QueryString("z")

'TB_FOTO_VENDA_CHEQUES
Dim BANCO_1, AGENCIA_1, CONTA_CORRENTE_1, VALOR_1, BOM_PARA_1, NOME_1, CPF_1, SE_TERCEIRO_1, FONE_1

'TB_FOTO_VENDA_CARTAO 
Dim VALOR, PARCELAS, NOME_TITULAR, GRAU_PARENTESCO, AUTENTICACAO, DOCUMENTO, DATA_AUTENTICACAO

'///////////////////////////////////////////////
'Gravar compra através do cartão de crédito
If Request.Form("CARTAO_GRAVAR") = "Gravar" then
Dim sql, CARTAO, VALOR_INFO, PARCELAS_INFO, NOME_TITULAR_INFO, GRAU_PARENTESCO_INFO, AUTENTICACAO_INFO, DOCUMENTO_INFO, DATA_AUTENTICACAO_INFO

CARTAO=Request.Form("CARTAO")
VALOR_INFO=Request.Form("VALOR")
PARCELAS_INFO=Request.Form("PARCELAS")
NOME_TITULAR_INFO=Ucase(Request.Form("NOME_TITULAR"))

If NOME_TITULAR_INFO = "#OUTRO" Then
	NOME_TITULAR_INFO = Ucase(Request.Form("NOME_OUTRO"))
End If

GRAU_PARENTESCO_INFO=Ucase(Request.Form("GRAU_PARENTESCO"))
AUTENTICACAO_INFO=Request.Form("AUTENTICACAO")
DOCUMENTO_INFO=Request.Form("DOCUMENTO")

sql="INSERT INTO TB_PEDIDOS_CARTAO ("&_
	"COD_PEDIDO ,"&_
	"CARTAO ,"&_
	"VALOR_TOTAL ,"&_
	"PARCELAS ,"&_
	"NOME_TITULAR ,"&_
	"GRAU_PARENTESCO "&_
	")"&_
	"VALUES ("&_
	COD_PEDIDO&", "&sqlTexto(CARTAO)&", '"&sqlNumero(VALOR_INFO)&"', "&sqlTexto(PARCELAS_INFO)&", "&sqlTexto(NOME_TITULAR_INFO)&", "&sqlTexto(GRAU_PARENTESCO_INFO)&")"
	AbrirConexao()
	objConexao.Execute(sql)
	'Response.Write(sql)
	FecharConexao()
	Response.Redirect("pag3_forma_pagamento.asp?cod_pedido="&criptografar(COD_PEDIDO)&"&msg=incluido")

End if

'----------------------------------------------------
%>
<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
<head>
<link type="text/css" rel="stylesheet" href="css/principal.css" media="screen"></link>
<meta http-equiv="Content-Type" content="text/html; charset=iso-8859-1" />
<title>Loja Virtual - Stillo's Produções e Eventos</title>



<style type="text/css">
<!--
.campoEscondido{
	display:none;
	visibility: hidden;
}
-->
</style></head>
<script language="javascript">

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


function validaForm(){

		d = document.addCartao
		if (!d.CARTAO[0].checked && !d.CARTAO[1].checked && !d.CARTAO[2].checked){
		alert("Escolha a operadora do cartão!");	
		return false;
		}
		
		if (d.VALOR.value == ""){
		alert("Digite o valor total!");	
		d.VALOR.focus();
		return false;
		}
		
		if (d.PARCELAS.value == ""){
		alert("Digite a quantidade de parcelas!");	
		d.PARCELAS.focus();
		return false;
		}
		if (d.NOME_TITULAR.value == ""){
			alert("Informe o nome do titular!");
			d.NOME_TITULAR.focus();
			return false;
		}else if(d.NOME_TITULAR.value == "#outro" && (d.NOME_OUTRO.value == "" || d.NOME_OUTRO.value == "Digite o nome do titular")){
			alert("Você informou que há outro nome de titular, por gentileza informe qual o nome do mesmo!");
			d.NOME_OUTRO.value = "";
			d.NOME_OUTRO.focus();
			return false;
		}	
		
}
function verificaNome(CAMPO,FORMULARIO,CAMPO_VOLTA){
	d = document[FORMULARIO]
	if (CAMPO.value == "#outro"){
		document.getElementById('NOME_OUTRO').style.visibility="visible";
		document.getElementById('NOME_OUTRO').style.display="block";
		d[CAMPO_VOLTA].value = "Digite o nome do titular"
		d[CAMPO_VOLTA].select();
	}else{
		document.getElementById('NOME_OUTRO').style.visibility="hidden";
		document.getElementById('NOME_OUTRO').style.display="none";
		d[CAMPO_VOLTA].value = ""
	}
}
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



		<span class="style2">Adicionar Pagamento: Cartão de Crédito</span>
		<div id="linha_preta"></div>
		<form method="post" name="addCartao">	
		<table width="95%" border="0" align="center" cellpadding="3" cellspacing="3">
  <tr>
    <td width="189"><div align="left">Cart&atilde;o:</div></td>
    <td width="360"><div align="left">
      <table border="0" cellspacing="0" cellpadding="0">
        <tr>
          <td width="20"><label>
            <input name="CARTAO" type="radio" value="VISA" />
            </label></td>
            <td width="39">VISA</td>
            <td width="20">
              <input name="CARTAO" type="radio" value="VISA ELECTRON" />
            </td>
            <td width="103">VISA ELECTRON </td>
            <td width="20">
              <input name="CARTAO" type="radio" value="MASTERCARD" />
            </td>
            <td width="80">MASTERCARD</td>
            <td width="20">
              <input name="CARTAO" type="radio" value="ELO" />
            </td>
            <td width="80">ELO</td>
            <td width="20">
              <input name="CARTAO" type="radio" value="AMERICAN EXPRESS" />
            </td>
            <td width="80">AMERICAN EXPRESS</td>
            <td width="20">
              <input name="CARTAO" type="radio" value="DINERS" />
            </td>
            <td width="80">DINERS</td>
            <td width="10">&nbsp;</td>
        </tr>
      </table>
    </div></td>
    </tr>
  <tr>
    <td><div align="left">Valor Total:</div></td>
    <td>
      <div align="left">
        <input name="VALOR" type="text" size="40" maxlength="10" />
        </div>
   </td>
    </tr>
  <tr>
    <td height="30"><div align="left">Quant. Parcelas:</div></td>
    <td><div align="left">
      <input onkeypress="mascara(this,soNumeros)" name="PARCELAS" type="text" size="40" maxlength="10" />
    </div></td>
  </tr>
  <tr>
    <td><div align="left">Nome Titular:</div></td>
    <td><div align="left">
    <select name="NOME_TITULAR" onchange="verificaNome(this,'addCartao','NOME_OUTRO')">
                <option>Selecione o nome do titular</option>
				<%
				AbrirConexao()
			sql = 	"SELECT TB_FICHAS_IDENTIFICACAO.COD_PRODUCAO, TB_FICHAS_IDENTIFICACAO.ALBUM, TB_FICHAS_IDENTIFICACAO.INICIAL, TB_FICHAS_IDENTIFICACAO.BRINDE, "&_
					"TB_FICHAS_IDENTIFICACAO.PRODUTO_AGREGADO, TB_FICHAS_IDENTIFICACAO.NOME_FORMANDO, TB_FICHAS_IDENTIFICACAO.COMISSAO, "&_
					"TB_PEDIDOS_FORMANDOS.COD_FORMANDO "&_
					"FROM TB_FICHAS_IDENTIFICACAO INNER JOIN TB_PEDIDOS_FORMANDOS ON "&_
					"TB_FICHAS_IDENTIFICACAO.COD_FORMANDO = TB_PEDIDOS_FORMANDOS.COD_FORMANDO "&_
					"WHERE TB_PEDIDOS_FORMANDOS.COD_PEDIDO = "&COD_PEDIDO
					
				Set rsFormsCor = objConexao.Execute(sql)
								
				While not rsFormsCor.Eof			
				%>
                <option value="<%=rsFormsCor("NOME_FORMANDO")%>"><%=rsFormsCor("NOME_FORMANDO")%></option>
                <%
				rsFormsCor.MoveNext()
				Wend
				
				rsFormsCor.Close
				Set rsFormsCor = Nothing
				FecharConexao()
				%>
                <option value="#outro">Outro nome...</option>
                </select>
                <div class="campoEscondido" id="NOME_OUTRO">
                <input name="NOME_OUTRO" type="text" size="40" maxlength="80" />
                </div>
      
    </div></td>
  </tr>
  <tr>
    <td><div align="left">Se for de terceiro informe o grau de parentesco:</div></td>
    <td><div align="left">
      <input name="GRAU_PARENTESCO" type="text" size="40" maxlength="50" />
    </div></td>
  </tr>
  <!--
  <tr>
    <td><div align="left">Autentica&ccedil;&atilde;o:</div></td>
    <td><div align="left">
      <input name="AUTENTICACAO" type="text" size="40" maxlength="50" />
    </div></td>
  </tr>
  <tr>
    <td><div align="left">Documento:</div></td>
    <td><div align="left">
      <input name="DOCUMENTO" type="text" size="40" maxlength="50" />
    </div></td>
  </tr>

  <tr>
    <td><div align="left">Data da Autentica&ccedil;&atilde;o:</div></td>
    <td><div align="left">
      <input name="DATA_AUTENTICACAO_DIA" type="text" size="2" maxlength="2" />      
      /
      <input name="DATA_AUTENTICACAO_MES" type="text" size="2" maxlength="2" />
      /
      <input name="DATA_AUTENTICACAO_ANO" type="text" size="4" maxlength="4" />
    </div></td>
  </tr>
    -->
  <tr>
    <td colspan="2"><div align="center">
      <input type="submit" onclick="return validaForm()" name="CARTAO_GRAVAR" value="Gravar" />
   &nbsp;&nbsp; <span style="padding-top:10px">
   <input name="button" type="button" onclick="history.go(-1)" value="Voltar" />
   </span></div></td>
    </tr>
</table>
		</form>

</p>
</div>
</td>
</tr>
</table>
<!-- #include file="rodape.asp" -->

</body>
</html>
