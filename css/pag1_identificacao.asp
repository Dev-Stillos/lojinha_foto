<!-- #include file="conexao.asp" -->
<!-- #include file="valida_usuario.asp" -->
<%
Dim botao

Dim NUMERO_PEDIDO, ESPECIE, FORMANDO, ENTIDADE_DE_ENSINO, CURSO, ANO, SEMESTRE, ALBUM, CEP, INICIAL, FATURADO, RETIRADO, BRINDES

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

%>


<!DOCTYPE html PUBLIC "-//W3C//DTD XHTML 1.0 Transitional//EN" "http://www.w3.org/TR/xhtml1/DTD/xhtml1-transitional.dtd">
<html xmlns="http://www.w3.org/1999/xhtml">
<head>
<meta http-equiv="Content-Type" content="text/html; charset=iso-8859-1" />
<link type="text/css" rel="stylesheet" href="css/principal.css" media="screen"></link>
<title>Loja Virtual - Stillo's Produções e Eventos</title>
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
		if (d.CURSO.value == ""){
		alert("Digite o curso do formando!");	
		d.CURSO.focus();
		return false;
		}
		if (d.ANO.value == ""){
		alert("Digite o ano de conclusão da turma!");	
		d.ANO.focus();
		return false;
		}
		if (!d.SEMESTRE[0].checked && !d.SEMESTRE[1].checked){
		alert("Escolha o semestre de conclusão da turma!");	
		return false;
		}
		if (d.ALBUM.value == ""){
		alert("Digite o número do álbum");	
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
<form style="margin:0px" method="post" name="dados" action="pag1_identificacao_confirm.asp">
<table width="100%" border="0" align="left" cellpadding="5" cellspacing="3">
  <tr>
    <td width="25%"><div align="left"><strong>Formando:</strong></div></td>
    <td width="75%"><label>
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
    <td><div align="left"><strong>Ano:</strong></div></td>
    <td>
      <div align="left">
        <input name="ANO" onkeypress="mascara(this,soNumeros)" type="text" value="<%=ANO%>" size="15" maxlength="4" />
        </div>
 </td>
  </tr>
  <tr>
    <td><div align="left"><strong>Semestre:</strong></div></td>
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
      <input name="CEP" value="<%=CEP%>" onkeypress="mascara(this,cep)" type="text" size="15" maxlength="8" />
    </div></td>
  </tr>
  <tr>
    <td><div align="left"><strong>Forma de Pagamento:</strong> </div></td>
    <td><div align="left">
      <table width="160" border="0" cellspacing="0" cellpadding="0">
          <tr>
            <td width="20"><label>
              <input name="FORMA_PAGAMENTO" type="radio" value="1" />
            </label></td>
            <td width="65">&Agrave; vista </td>
            <td width="20"><input name="FORMA_PAGAMENTO" type="radio" value="2" /></td>
            <td width="52">Faturado</td>
            </tr>
          </table>
    </div></td>
  </tr>
  <tr>
    <td colspan="2"><div align="center">
      <label>
      <input name="bot1" onclick="return validaForm()" type="submit" value="AVANÇAR" />
      </label>
      <p>&nbsp;</p>
    </div></td>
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
