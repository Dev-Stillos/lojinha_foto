<%
if Session("COD_VENDEDOR") = Empty then
Response.Redirect("http://stillos.net/loja")
end if

%>
<%
Dim botao

Dim NUMERO_PEDIDO, ESPECIE, FORMANDO, ENTIDADE_DE_ENSINO, CURSO, ANO, SEMESTRE, ALBUM, CEP, INICIAL, FATURADO, RETIRADO, BRINDES, OBSERVACAO

ESPECIE=Request.Form("ESPECIE")
FORMANDO=Request.Form("FORMANDO")
ENTIDADE_DE_ENSINO=Request.Form("ENTIDADE_DE_ENSINO")
CURSO=Request.Form("CURSO")
ANO=Request.Form("ANO")
SEMESTRE=Request.Form("SEMESTRE")
ALBUM=Request.Form("ALBUM")
CEP=Request.Form("CEP")
EM_DINHEIRO=Request.Form("EM_DINHEIRO")
INICIAL=Request.Form("INICIAL")
FATURADO=Request.Form("FATURADO")
RETIRADO=Request.Form("RETIRADO")
BRINDES=Request.Form("BRINDES")
OBSERVACAO=Request.Form("OBSERVACAO")

%>


<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
<head>
<meta http-equiv="Content-Type" content="text/html; charset=iso-8859-1" />
<link type="text/css" rel="stylesheet" href="css/principal.css" media="screen"></link>
<title>Loja Virtual - Stillo's Produções e Eventos</title>
<style type="text/css">
<!--
.style3 {font-size: 13px}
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
function validaForm(){

		d = document.dados
		if (d.COD_FORMANDO1.value == ""){
			alert("Digite pelo menos um código de formando!");	
			d.COD_FORMANDO1.focus();
			return false;
		}
		
		//if (d.DATA_VENDA_DIA.value == "" && d.DATA_VENDA_MES.value == "" && d.DATA_VENDA_ANO.value ==""){
		//	alert("Digite a data da venda completa (dd/mm/aaaa).");	
		//	d.DATA_VENDA_DIA.focus();
		//	return false;
	//	}
		//	var dataForm 	= new Date(d.DATA_VENDA_ANO.value,d.DATA_VENDA_MES.value-1,d.DATA_VENDA_DIA.value);
		//	var dataAtual	= new Date();
			
		//	if (dataForm > dataAtual) {
		//		alert('Atenção a data informada da venda é maior que a data atual, por favor corriga.');
		//		d.DATA_VENDA_DIA.focus();
		//		return false;
			//}
}
</script>

<body>
<table id="tb_p" align="center" cellpadding="0" cellspacing="0">
<tr>
<td><img src="imagens/cabecalho.jpg" width="688" height="109" /></td>
</tr>
<tr>
<td>
  <div align="center">

    <p><img style="pa" src="imagens/1_passo.jpg" width="688" height="80" /></p>
  </div></td>
</tr>
<tr>
<td align="center">
<div id="tb_principal"> 
  <p align="center"><span class="style2">PEDIDO EXTRA </span></p>
  <p align="left"><span class="style2">    Para dar in&iacute;cio informe o(s) c&oacute;digo(s) completo(s) do(s) formando(s) no(s) campo(s) abaixo, sem o h&iacute;fen:</span><br />
      <span class="style1 style3">*Para pedidos com mais de um formando utilize os campos extras, at&eacute; 4 formandos no mesmo pedido.   </span></p>
  <form style="margin:0px" method="post" name="dados" action="pedidos_extras_parte1_formandos_confirmacao.asp">
    <table width="100%" border="0" align="left" cellpadding="5" cellspacing="3">
  <%If Request.QueryString("msg") <> Empty then%>
  <tr bgcolor="#FF9393">
    <td colspan="2">
      <div align="center"><strong><%=Request.QueryString("msg")%></strong></div></td>
    </tr>
  <%End If%>
  <tr>
    <td width="21%"><div align="left"><strong>*Data da Venda:</strong></div></td>
    <td width="79%">
      <div align="left">
<input onkeypress="mascara(this,soNumeros)" name="DATA_VENDA_DIA" type="text" size="2" maxlength="2" />
/ 
<input onkeypress="mascara(this,soNumeros)" name="DATA_VENDA_MES" type="text" size="2" maxlength="2" /> 
/ 
<input onkeypress="mascara(this,soNumeros)" name="DATA_VENDA_ANO" type="text" size="4" maxlength="4" />    
&nbsp; (dd/mm/aaaa)</div>   </td>
  </tr>
  	
  <tr>
    <td width="21%"><div align="left"><strong>*C&oacute;d. Formando 1:</strong></div></td>
    <td width="79%">
      <div align="left">
        <input onkeypress="mascara(this,soNumeros)" name="COD_FORMANDO1" type="text" size="20" maxlength="9" />
      </div>   </td>
  </tr>
  <tr>
    <td><div align="left">C&oacute;d. Formando 2:</div></td>
    <td><div align="left">
      <input onkeypress="mascara(this,soNumeros)" name="COD_FORMANDO2" type="text" size="20" maxlength="9" />
    </div></td>
  </tr>
  <tr>
    <td><div align="left">C&oacute;d. Formando 3:</div></td>
    <td><div align="left">
      <input onkeypress="mascara(this,soNumeros)" name="COD_FORMANDO3" type="text" size="20" maxlength="9" />
    </div></td>
  </tr>
  <tr>
    <td><div align="left">C&oacute;d. Formando 4:</div></td>
    <td>
      <div align="left">
        <input onkeypress="mascara(this,soNumeros)" name="COD_FORMANDO4" type="text" size="20" maxlength="9" />
      </div> </td>
  </tr>
  <tr>
    <td valign="top">

      <div align="left">Observa&ccedil;&otilde;es: </div></td>
    <td><div align="left">
      <textarea name="OBSERVACAO" cols="40" rows="4"></textarea>
    </div></td>
  </tr>
  <tr>
    <td colspan="2">
  
<div align="left">* - Campos obrigat&oacute;rios</div>

	</td>
  </tr>
  <tr>
    <td colspan="2"><div align="center">
    <div id="botaoAdd">
      <input name="bot1" onclick="return validaForm()" type="submit" value="AVANÇAR" />
    </div>
	<div id="addFormandos"></div>
	  </div></td>
  </tr>
  <tr>
  <td colspan="2">&nbsp;</td>
  </tr>
</table>
</form>
</div>
</td>
</tr>
</table>
<!-- #include file="rodape.asp" -->
</body>
</html>
