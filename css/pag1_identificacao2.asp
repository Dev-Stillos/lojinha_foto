<!-- #include file="conexao.asp" -->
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
<title>Loja Virtual - Stillo's Produ��es e Eventos</title>
<style type="text/css">
<!--
#addForm1 {
visibility: hidden;
display:none;
}
#addForm2 {
visibility: hidden;
display:none;
}
#addForm3 {
visibility: hidden;
display:none;
}
#addFormandos{
visibility: hidden;
display:none;

}
#botaoAdd2{
visibility: hidden;
display:none;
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
function validaForm(){

		d = document.dados
		if (d.FORMANDO.value == ""){
		alert("Digite o nome do formando!");	
		d.FORMANDO.focus();
		return false;
		}
		if (d.ENTIDADE_DE_ENSINO.value == ""){
		alert("Digite a entidade de ensino do formando!");	
		d.ENTIDADE_DE_ENSINO.focus();
		return false;
		}
		if (d.CURSO.value == ""){
		alert("Digite o curso do formando!");	
		d.CURSO.focus();
		return false;
		}
		if (d.ANO.value == ""){
		alert("Digite o ano de conclus�o da turma!");	
		d.ANO.focus();
		return false;
		}
		if (!d.SEMESTRE[0].checked && !d.SEMESTRE[1].checked){
		alert("Escolha o semestre de conclus�o da turma!");	
		return false;
		}
		if (d.ALBUM.value == ""){
		alert("Digite o n�mero do �lbum");	
		d.ALBUM.focus();
		return false;
		}
		
		if (d.INICIAL.value == ""){
		alert("Digite a quantidade inicial de fotos!");	
		d.INICIAL.focus();
		return false;
		}
		
		if (d.FATURADO.value == ""){
		alert("Digite a quantidade de fotos faturadas!");	
		d.FATURADO.focus();
		return false;
		}
		
		if (d.RETIRADO.value == ""){
		alert("Digite a quantidade retirada!");	
		d.RETIRADO.focus();
		return false;
		}
		
		if (d.CEP.value == ""){
		alert("Digite o CEP do formando!");	
		d.CEP.focus();
		return false;
		}
		
		if (d.NOME_COMPLETO.value == ""){
		alert("Digite o nome completo do aluno!");	
		d.NOME_COMPLETO.focus();
		return false;
		}
		if (!d.FORMA_PAGAMENTO[0].checked && !d.FORMA_PAGAMENTO[1].checked){
		alert("Escolha a forma de pagamento!");	
		return false;
		}			
		
}

//adicionarFormandos
//addForm2

function Parte1(){
//Mostra caixa com sele��o
document.getElementById('addFormandos').style.visibility="visible";
document.getElementById('addFormandos').style.display="block";

//Oculta Bot�o Avan�ar
document.getElementById('botaoAdd').style.visibility="hidden";
document.getElementById('botaoAdd').style.display="none";

}

function parte1volta() {

document.getElementById('addFormandos').style.visibility="hidden";
document.getElementById('addFormandos').style.display="none";


document.getElementById('botaoAdd').style.visibility="visible";
document.getElementById('botaoAdd').style.display="block";

document.getElementById('botaoAdd2').style.visibility="hidden";
document.getElementById('botaoAdd2').style.display="none";

limparFormularios()

}

function Parte2(){

	//Mostra bot�o Avan�ar 2
	document.getElementById('botaoAdd2').style.visibility="visible";
	document.getElementById('botaoAdd2').style.display="block";
	//
	document.getElementById('addForm1').style.visibility="hidden";
	document.getElementById('addForm1').style.display="none";
	document.getElementById('addForm2').style.visibility="hidden";
	document.getElementById('addForm2').style.display="none";
	document.getElementById('addForm3').style.visibility="hidden";
	document.getElementById('addForm3').style.display="none";
	
	d = document.dados
	if (d.adicionarFormandos.value == 1){
	document.getElementById('addForm1').style.visibility="visible";
	document.getElementById('addForm1').style.display="block";	
	}
	else if (d.adicionarFormandos.value == 2) {
	document.getElementById('addForm1').style.visibility="visible";
	document.getElementById('addForm2').style.visibility="visible";
	document.getElementById('addForm1').style.display="block";
	document.getElementById('addForm2').style.display="block";	
	}
	else if  (d.adicionarFormandos.value == 3) {
	document.getElementById('addForm1').style.visibility="visible";
	document.getElementById('addForm2').style.visibility="visible";
	document.getElementById('addForm3').style.visibility="visible";
	document.getElementById('addForm1').style.display="block";
	document.getElementById('addForm2').style.display="block";	
	document.getElementById('addForm3').style.display="block";		
	
	}
	else {
	document.getElementById('addForm1').style.visibility="hidden";
	document.getElementById('addForm2').style.visibility="hidden";
	document.getElementById('addForm3').style.visibility="hidden";
	document.getElementById('addForm1').style.display="block";	
	document.getElementById('addForm2').style.display="block";			
	document.getElementById('addForm3').style.display="block";		
	}
}

function limparFormularios(){

d = document.dados

d.FORMANDO2.value = ""
d.CURSO2.value = ""
d.ALBUM2.value = ""
d.INICIAL2.value = ""
d.FATURADO2.value = ""
d.RETIRADO2.value = ""
d.BRINDES2.value = ""

d.FORMANDO3.value = ""
d.CURSO3.value = ""
d.ALBUM3.value = ""
d.INICIAL3.value = ""
d.FATURADO3.value = ""
d.RETIRADO3.value = ""
d.BRINDES3.value = ""

d.FORMANDO4.value = ""
d.CURSO4.value = ""
d.ALBUM4.value = ""
d.INICIAL4.value = ""
d.FATURADO4.value = ""
d.RETIRADO4.value = ""
d.BRINDES4.value = ""

}

function voltarPagina() {

d = document.dados

	if (d.adicionarFormandos.value => 1){

	//Parte1()
	//Parte2()
	alert("ok")

	}


 

}

</script>

<body onload="voltarPagina()">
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
<form style="margin:0px" method="post" name="dados" action="pag1_identificacao_confirm2.asp">
<table width="100%" border="0" align="left" cellpadding="5" cellspacing="3">
  <tr>
    <td width="27%"><div align="left"><strong>Formando:</strong></div></td>
    <td width="73%"><label>
      <div align="left">
        <input name="FORMANDO" value="<%=FORMANDO%>" type="text" size="50" maxlength="50" />
        </div>
    </label></td>
  </tr>
  <tr>
    <td><div align="left"><strong>Entidade de Ensino:</strong> </div></td>
    <td><div align="left">
      <input name="ENTIDADE_DE_ENSINO" value="<%=ENTIDADE_DE_ENSINO%>" type="text" size="50" maxlength="50" />
    </div></td>
  </tr>
  <tr>
    <td><div align="left"><strong>Curso:</strong></div></td>
    <td><div align="left">
      <input name="CURSO" value="<%=CURSO%>" type="text" size="50" maxlength="50" />
    </div></td>
  </tr>
  <tr>
    <td><div align="left"><strong>Ano de Conclus&atilde;o:</strong></div></td>
    <td>
      <div align="left">
        <input name="ANO" onkeypress="mascara(this,soNumeros)" type="text" value="<%=ANO%>" size="15" maxlength="4" />
      </div>
 </td>
  </tr>
  <tr>
    <td><div align="left"><strong>Semestre de Conclus&atilde;o:</strong></div></td>
    <td><div align="left">
      <table width="300" border="0" cellspacing="0" cellpadding="0">
        <tr>
          <td width="31">
            <div align="left">
              <input name="SEMESTRE" type="radio" value="j" />
            </div>
       </td>
            <td width="62"><div align="left">Julho </div></td>
            <td width="30"><div align="left">
              <input name="SEMESTRE" type="radio" value="d" />
            </div></td>
            <td width="76"><div align="left">Dezembro</div></td>
            <td width="19"><div align="left"></div></td>
            <td width="82"><div align="left"></div></td>
          </tr>
      </table>
    </div></td>
  </tr>
  <tr>
    <td><div align="left"><strong>&Aacute;lbum:</strong></div></td>
    <td><div align="left">
      <input name="ALBUM" onkeypress="mascara(this,soNumeros)" type="text" value="<%=ALBUM%>" size="15" maxlength="8" />
    </div></td>
  </tr>
  <tr>
    <td><div align="left"><strong>Inicial:</strong></div></td>
    <td><div align="left">
      <input name="INICIAL" onkeypress="mascara(this,soNumeros)" type="text" value="<%=INICIAL%>" size="15" maxlength="8" />
    </div></td>
  </tr>
  <tr>
    <td><div align="left"><strong>Faturado:</strong></div></td>
    <td><div align="left">
      <input name="FATURADO" value="<%=FATURADO%>" onkeypress="mascara(this,soNumeros)" type="text" size="15" maxlength="8" />
    </div></td>
  </tr>
  <tr>
    <td><div align="left"><strong>Retirados:</strong></div></td>
    <td><div align="left">
      <input name="RETIRADO" value="<%=RETIRADO%>" onkeypress="mascara(this,soNumeros)" type="text" size="15" maxlength="8" />
    </div></td>
  </tr>
  <tr>
    <td><div align="left"><strong>Brinde:</strong></div></td>
    <td><div align="left">
      <input name="BRINDES" value="<%=BRINDES%>" type="text" onkeypress="mascara(this,soNumeros)" size="15" maxlength="8" />
    (N&atilde;o obrigat&oacute;rio)</div></td>
  </tr>
  <tr>
    <td><div align="left"><strong>CEP:</strong></div></td>
    <td><div align="left">
      <input name="CEP" value="<%=CEP%>" onkeypress="mascara(this,cep)" type="text" size="15" maxlength="9" />
    </div></td>
  </tr>
  <tr>
    <td><div align="left"><strong>Forma de Pagamento:</strong> </div></td>
    <td><div align="left">
      <table width="160" border="0" cellspacing="0" cellpadding="0">
          <tr>
            <td width="20">
              <input name="FORMA_PAGAMENTO" type="radio" value="1" />
            </td>
            <td width="65">&Agrave; vista </td>
            <td width="20"><input name="FORMA_PAGAMENTO" type="radio" value="2" /></td>
            <td width="52">Faturado</td>
            </tr>
          </table>
    </div></td>
  </tr>
  <tr>
    <td valign="top"><div align="left"><strong>Observa&ccedil;&atilde;o:</strong> </div></td>
    <td><div align="left">
      <textarea name="OBSERVACAO" cols="35" rows="3"></textarea>
    </div></td>
  </tr>
  <tr>
    <td valign="top"><div align="left"><strong>Adicionar Formando :</strong> </div></td>
    <td><div id="textFormando" align="left">Dever&aacute; ser utilizado somente quando houver mais de um formando por pedido. <a onclick="Parte1()" href="#">Clique aqui para adicionar formandos no mesmo pedido.</a></div></td>
  </tr>
  <tr>
    <td colspan="2"><div align="center">
    <div id="botaoAdd">
      <input name="bot1" onclick="return validaForm()" type="submit" value="AVAN�AR" />
    </div>
	<div id="addFormandos">
	<table width="480" cellpadding="5" cellspacing="5" bgcolor="#E2E2E2">
	<tr>
	<td width="173"><div align="right"><strong>Adicionar:</strong> </div></td>
	<td width="93"><select onchange="Parte2()" name="adicionarFormandos">
	<option selected="selected" value="">Selecione</option>
	<option value="1">1</option>
	<option value="2">2</option>
	<option value="3">3</option>
    </select> </td>
	<td width="162"><div align="right"><a href="#" onclick="parte1volta()">Voltar para 1 formando</a> </div></td>
	</tr>
	</table>
      <table width="100%" border="0" cellpadding="3" cellspacing="3">
<tr>
<td>
<div id="addForm1">
<table width="100%" border="0" cellpadding="3" cellspacing="3">
       <tr bgcolor="#D6D6D6">
          <td colspan="2"><div align="center"><em><strong>Adicionar Formando 2 </strong></em></div></td>
          </tr>
	    <tr bordercolor="#FFFFFF">
          <td width="27%"><div align="left"><strong>Nome:</strong></div></td>
          <td width="73%">            <div align="left">
            <input name="FORMANDO2" value="" type="text" size="50" maxlength="50" />          
          </div></td>
        </tr>
        <tr bordercolor="#FFFFFF">
          <td><div align="left"><strong>Curso:</strong></div></td>
          <td>              <div align="left">
            <input name="CURSO2" value="" type="text" size="50" maxlength="50" />              
          </div></td>
        </tr>
   <tr>
    <td><div align="left"><strong>&Aacute;lbum:</strong></div></td>
    <td>      <div align="left">
      <input name="ALBUM2" onkeypress="mascara(this,soNumeros)" type="text" value="" size="15" maxlength="8" />    
    </div></td></tr>
  <tr>
    <td><div align="left"><strong>Inicial:</strong></div></td>
    <td>      <div align="left">
      <input name="INICIAL2" onkeypress="mascara(this,soNumeros)" type="text" value="" size="15" maxlength="8" />    
    </div></td></tr>
  <tr>
    <td><div align="left"><strong>Faturado:</strong></div></td>
    <td>      <div align="left">
      <input name="FATURADO2" value="" onkeypress="mascara(this,soNumeros)" type="text" size="15" maxlength="8" />    
    </div></td></tr>
  <tr>
    <td><div align="left"><strong>Retirados:</strong></div></td>
    <td>      <div align="left">
      <input name="RETIRADO2" value="" onkeypress="mascara(this,soNumeros)" type="text" size="15" maxlength="8" />    
    </div></td></tr>
  <tr>
    <td><div align="left"><strong>Brinde:</strong></div></td>
    <td>
            <div align="left">
              <input name="BRINDES2" value="" type="text" onkeypress="mascara(this,soNumeros)" size="15" maxlength="8" />
              (N&atilde;o obrigat&oacute;rio)</div></td></tr>
 </table>
 </div>
 <div id="addForm2">
<table width="100%" border="0" cellpadding="3" cellspacing="3">  
       <tr bgcolor="#D6D6D6">
          <td colspan="2"><div align="center"><em><strong>Adicionar Formando 3 </strong></em></div></td>
          </tr>
	    <tr bordercolor="#FFFFFF">
          <td width="27%"><div align="left"><strong>Nome:</strong></div></td>
          <td width="73%"><div align="left">
            <input name="FORMANDO3" value="" type="text" size="50" maxlength="50" />
          </div></td>
        </tr>
        <tr bordercolor="#FFFFFF">
          <td><div align="left"><strong>Curso:</strong></div></td>
          <td><div align="left">
            <input name="CURSO3" value="" type="text" size="50" maxlength="50" />
          </div></td>
        </tr>
   <tr>
    <td><div align="left"><strong>&Aacute;lbum:</strong></div></td>
    <td>
      <div align="left">
        <input name="ALBUM3" onkeypress="mascara(this,soNumeros)" type="text" value="" size="15" maxlength="8" />
        </div></td></tr>
  <tr>
    <td><div align="left"><strong>Inicial:</strong></div></td>
    <td>
      <div align="left">
        <input name="INICIAL3" onkeypress="mascara(this,soNumeros)" type="text" value="" size="15" maxlength="8" />
        </div></td></tr>
  <tr>
    <td><div align="left"><strong>Faturado:</strong></div></td>
    <td>
      <div align="left">
        <input name="FATURADO3" value="" onkeypress="mascara(this,soNumeros)" type="text" size="15" maxlength="8" />
        </div></td></tr>
  <tr>
    <td><div align="left"><strong>Retirados:</strong></div></td>
    <td>
      <div align="left">
        <input name="RETIRADO3" value="" onkeypress="mascara(this,soNumeros)" type="text" size="15" maxlength="8" />
        </div></td></tr>
  <tr>
    <td><div align="left"><strong>Brinde:</strong></div></td>
    <td>
      <div align="left">
        <input name="BRINDES3" value="" type="text" onkeypress="mascara(this,soNumeros)" size="15" maxlength="8" />
        (N&atilde;o obrigat&oacute;rio)</div></td></tr>
 </table>
 </div>
 <div id="addForm3">
 <table width="100%" border="0" cellpadding="3" cellspacing="3">
       <tr bgcolor="#D6D6D6">
          <td colspan="2"><div align="center"><em><strong>Adicionar Formando 4 </strong></em></div></td>
          </tr>
	    <tr bordercolor="#FFFFFF">
          <td width="27%"><div align="left"><strong>Nome:</strong></div></td>
          <td width="73%"><div align="left">
            <input name="FORMANDO4" value="" type="text" size="50" maxlength="50" />
          </div></td>
        </tr>
        <tr bordercolor="#FFFFFF">
          <td><div align="left"><strong>Curso:</strong></div></td>
          <td><div align="left">
            <input name="CURSO4" value="" type="text" size="50" maxlength="50" />
          </div></td>
        </tr>
   <tr>
    <td><div align="left"><strong>&Aacute;lbum:</strong></div></td>
    <td>
      <div align="left">
        <input name="ALBUM4" onkeypress="mascara(this,soNumeros)" type="text" value="" size="15" maxlength="8" />
        </div></td></tr>
  <tr>
    <td><div align="left"><strong>Inicial:</strong></div></td>
    <td>
      <div align="left">
        <input name="INICIAL4" onkeypress="mascara(this,soNumeros)" type="text" value="" size="15" maxlength="8" />
        </div></td></tr>
  <tr>
    <td><div align="left"><strong>Faturado:</strong></div></td>
    <td>
      <div align="left">
        <input name="FATURADO4" value="" onkeypress="mascara(this,soNumeros)" type="text" size="15" maxlength="8" />
        </div></td></tr>
  <tr>
    <td><div align="left"><strong>Retirados:</strong></div></td>
    <td>
      <div align="left">
        <input name="RETIRADO4" value="" onkeypress="mascara(this,soNumeros)" type="text" size="15" maxlength="8" />
        </div></td></tr>
  <tr>
    <td><div align="left"><strong>Brinde:</strong></div></td>
    <td>
      <div align="left">
        <input name="BRINDES4" value="" type="text" onkeypress="mascara(this,soNumeros)" size="15" maxlength="8" />
        (N&atilde;o obrigat&oacute;rio)</div></td></tr>
  </table>
  </div>
  </td>
  </tr>
  
      </table>
    </div>
	  </div></td>
  </tr>
  <tr>
  <td colspan="2">
      <div id="botaoAdd2">
        <div align="center">
          <input name="bot1" onclick="return validaForm2()" type="submit" value="AVAN�AR" />
        </div>
      </div>
  </td>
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
