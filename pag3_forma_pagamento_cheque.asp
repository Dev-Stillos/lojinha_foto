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

Dim chave, DATA_NOVA, DATA_ANTIGA


'TB_FOTO_VENDA_CHEQUES
Dim BANCO_1, AGENCIA_1, CONTA_CORRENTE_1, VALOR_1, BOM_PARA_1, NOME_1, CPF_1, SE_TERCEIRO_1, FONE_1

'TB_FOTO_VENDA_CARTAO 
Dim VALOR, PARCELAS, NOME_TITULAR, GRAU_PARENTESCO, AUTENTICACAO, DOCUMENTO, DATA_AUTENTICACAO

'------------------------------------------------
'GRAVA CHEQUE INDIVIDUAL//////////
if Request.Form("GRAVAR_CHEQUE_INDIVIDUAL")	= "Gravar" then

Dim sql, BANCO, AGENCIA, CONTA_CORRENTE, NUMERO_CHEQUE, VALOR_IN, BOM_PARA_DIA, BOM_PARA_MES, BOM_PARA_ANO, NOME, CPF, SE_TERCEIRO, FONE

BANCO=Request.Form("BANCO")
AGENCIA=Request.Form("AGENCIA")
CONTA_CORRENTE=Request.Form("CONTA_CORRENTE")
NUMERO_CHEQUE=Request.Form("NUMERO_CHEQUE")
VALOR_IN=Request.Form("VALOR")
BOM_PARA_DIA=Request.Form("BOM_PARA_DIA")
BOM_PARA_MES=Request.Form("BOM_PARA_MES")
BOM_PARA_ANO=Request.Form("BOM_PARA_ANO")
NOME=Ucase(Request.Form("NOME"))

If NOME = "#OUTRO" Then
	NOME = Ucase(Request.Form("NOME_OUTRO"))
End If

'VERIFICAR SE ESTÁ FUNCIONANDO, SE ESTIVER FAZ O MESMO PARA VÁRIOS CHEQUE E CARTÃO DE CRÉDITO TAMBÉM

CPF=Request.Form("CPF")
CPF=Replace(CPF,".","")
CPF=Replace(CPF,"-","")

SE_TERCEIRO=Ucase(Request.Form("SE_TERCEIRO"))
FONE=Request.Form("FONE")

sql="INSERT INTO TB_PEDIDOS_CHEQUE ( "&_
	"COD_PEDIDO , "&_
	"BANCO , "&_
	"AGENCIA , "&_
	"CONTA_CORRENTE , "&_
	"NUMERO_CHEQUE , "&_
	"VALOR , "&_
	"BOM_PARA , "&_
	"NOME , "&_
	"CPF , "&_
	"SE_TERCEIRO , "&_
	"FONE "&_
	" ) VALUES ( "&_
	COD_PEDIDO&", "&BANCO&", "&sqlTexto(AGENCIA)&", "&sqlTexto(CONTA_CORRENTE)&", "&sqlTexto(NUMERO_CHEQUE)&", '"&sqlNumero(VALOR_IN)&"', "&sqlTexto(BOM_PARA_ANO&"-"&BOM_PARA_MES&"-"&BOM_PARA_DIA)&", "&sqlTexto(NOME)&", "&sqlTexto(CPF)&", "&sqlTexto(SE_TERCEIRO)&", "&sqlTexto(FONE)&")"

	AbrirConexao()
	objConexao.Execute(sql)
	FecharConexao()
	Response.Redirect("pag3_forma_pagamento.asp?cod_pedido="&criptografar(COD_PEDIDO)&"&msg=incluido")

end if
'------------------------------------------------
'GRAVA DIVERSOS CHEQUES //////////////////////
'1ª Parte
If Request.Form("DIVERSOS_CHEQUES") = "Avançar" then

Session("QTD_CHEQUES")			=	Request.Form("QTD_CHEQUES")
Session("NOME_TP2")				=	Ucase(Request.Form("NOME_TP2"))

If Session("NOME_TP2") = "#OUTRO" Then
	Session("NOME_TP2")	 = Ucase(Request.Form("NOME_OUTRO"))
End If

Session("SE_TERCEIRO_TP2")		=	Request.Form("SE_TERCEIRO_TP2")
Session("FONE_TP2")				=	Request.Form("FONE_TP2")
Session("CPF_TP2")				=	Request.Form("CPF_TP2")
Session("BANCO_TP2")			=	Request.Form("BANCO_TP2")
Session("AGENCIA_TP2")			=	Request.Form("AGENCIA_TP2")
Session("CONTA_CORRENTE_TP2")	=	Request.Form("CONTA_CORRENTE_TP2")
Session("CPF_TP2") 				=	Replace(Session("CPF_TP2"),".","")
Session("CPF_TP2") 				=	Replace(Session("CPF_TP2"),"-","")
'PADRÕES
Session("VALOR_TP2")			=	Request.Form("VALOR_TP2")
Session("NUM_PRIMEIRO_CHEQUE")	= 	Request.Form("NUM_PRIMEIRO_CHEQUE")

Dim ANO_PRIMEIRO_CHEQUEqqr

If Len(Request.Form("ANO_PRIMEIRO_CHEQUE")) = 2 then
ANO_PRIMEIRO_CHEQUEqqr = "20"& Request.Form("ANO_PRIMEIRO_CHEQUE")
else
ANO_PRIMEIRO_CHEQUEqqr = Request.Form("ANO_PRIMEIRO_CHEQUE") 
end if

Session("DATA_INICIAL") 		= ANO_PRIMEIRO_CHEQUEqqr&"-"&Request.Form("MES_PRIMEIRO_CHEQUE")&"-"&Request.Form("DIA_PRIMEIRO_CHEQUE") 
Session("PREFIXO_PRIMEIRO_CHEQUE")=	Ucase(Request.Form("PREFIXO_PRIMEIRO_CHEQUE"))


end if

if Request.Form("GRAVAR_DIVERSOS_CHEQUES_FINAL") = "Gravar" then
Dim sql2

AbrirConexao()
	For i=0 to Session("QTD_CHEQUES")-1
	
	sql2="INSERT INTO TB_PEDIDOS_CHEQUE ( "&_
		"COD_PEDIDO , "&_
		"BANCO , "&_
		"AGENCIA , "&_
		"CONTA_CORRENTE , "&_
		"NUMERO_CHEQUE , "&_
		"VALOR , "&_
		"BOM_PARA , "&_
		"NOME , "&_
		"CPF , "&_
		"SE_TERCEIRO , "&_
		"FONE "&_
		" ) VALUES ( "&_
		COD_PEDIDO&", "&Session("BANCO_TP2")&", "&sqlTexto(Session("AGENCIA_TP2"))&", "&sqlTexto(Session("CONTA_CORRENTE_TP2"))&", "&sqlTexto(Request.Form("NUM_CHEQUES_"&i+1))&", '"&sqlNumero(Request.Form("VALOR_CHEQUE_"&i+1))&"', "&sqlTexto(Request.Form("BOM_PARA_ANO_"&i+1)&"-"&Request.Form("BOM_PARA_MES_"&i+1)&"-"&Request.Form("BOM_PARA_DIA_"&i+1))&", "&sqlTexto(Ucase(Session("NOME_TP2")))&", "&sqlTexto(Session("CPF_TP2"))&", "&sqlTexto(Ucase(Session("SE_TERCEIRO_TP2")))&", "&sqlTexto(Session("FONE_TP2"))&")"
	
	objConexao.Execute(sql2)
	sql2 = ""
	Next
FecharConexao()
Response.Redirect("pag3_forma_pagamento.asp?cod_pedido="&criptografar(COD_PEDIDO)&"&msg=incluido")

end if
'------------------------------------------------
'////////////////////////////////////////
'Matrix para os meses
Dim meses(12)

meses(1) = 31
'meses(2) = este é a parte  
meses(3) = 31
meses(4) = 30
meses(5) = 31
meses(6) = 30
meses(7) = 31
meses(8) = 31
meses(9) = 30
meses(10)= 31
meses(11)= 30
meses(12)= 31

if year(now) Mod 4 = 0 then
meses(2) = 29
else
meses(2) = 28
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
.style3 {color: #CC0000}
.style5 {font-size: 9px}
.style7 {font-size: 11px}
.campoEscondido{
	display:none;
	visibility: hidden;
}
-->
</style>
</head>

<script language="javascript">
function validaForm(){

		d = document.Cheque1
		if (d.NOME.value == ""){
			alert("Informe o nome do titular!");
			d.NOME.focus();
			return false;
		}else if(d.NOME.value == "#outro" && (d.NOME_OUTRO.value == "" || d.NOME_OUTRO.value == "Digite o nome do titular")){
			alert("Você informou que há outro nome de titular, por gentileza informe qual o nome do mesmo!");
			d.NOME_OUTRO.value = "";
			d.NOME_OUTRO.focus();
			return false;
		}	
		if (d.FONE.value == ""){
			alert("Digite o telefone do titular do cheque!");	
			d.FONE.focus();
			return false;
		}		
		if (d.BANCO.value == ""){
			alert("Digite o número do banco!");	
			d.BANCO.focus();
			return false;
		}		
		if (d.AGENCIA.value == ""){
			alert("Digite o número da agência!");	
			d.AGENCIA.focus();
			return false;
		}
		if (d.CONTA_CORRENTE.value == ""){
			alert("Digite o nome do formando!");	
			d.CONTA_CORRENTE.focus();
			return false;
		}
		if (d.NUMERO_CHEQUE.value == ""){
			alert("Digite o número do cheque!");	
			d.NUMERO_CHEQUE.focus();
			return false;
		}		
		if (d.VALOR.value == ""){
			alert("Digite o valor do cheque!");	
			d.VALOR.focus();
			return false;
		}
		if (d.NUMERO_CHEQUE.value == ""){
			alert("Digite o número do cheque");	
			d.NUMERO_CHEQUE.focus();
			return false;
		}	
		if (d.BOM_PARA_DIA.value == "" || d.BOM_PARA_MES.value == ""  || d.BOM_PARA_ANO.value == ""){
			alert("Digite a data completa do campo Bom Para!");	
			d.BOM_PARA_DIA.focus();
			return false;
		}
	

}
function validaForm2(){

		d = document.addcheques_verios
		if (d.NOME_TP2.value == ""){
			alert("Informe o nome do titular!");
			d.NOME_TP2.focus();
			return false;
		}else if(d.NOME_TP2.value == "#outro" && (d.NOME_OUTRO.value == "" || d.NOME_OUTRO.value == "Digite o nome do titular")){
			alert("Você informou que há outro nome de titular, por gentileza informe qual o nome do mesmo!");
			d.NOME_OUTRO.value = "";
			d.NOME_OUTRO.focus();
			return false;
		}	
		
		if (d.FONE_TP2.value == ""){
		alert("Digite o telefone do titular do cheque!");	
		d.FONE_TP2.focus();
		return false;
		}
		
		if (d.BANCO_TP2.value == ""){
		alert("Digite o banco!");	
		d.BANCO_TP2.focus();
		return false;
		}
		
		if (d.AGENCIA_TP2.value == ""){
		alert("Digite a agência!");	
		d.AGENCIA_TP2.focus();
		return false;
		}
		if (d.CONTA_CORRENTE_TP2.value == ""){
		alert("Digite a conta corrente!");	
		d.CONTA_CORRENTE_TP2.focus();
		return false;
		}		
		if (d.NUM_PRIMEIRO_CHEQUE.value == ""){
		alert("Digite o número do 1º Cheque!");	
		d.NUM_PRIMEIRO_CHEQUE.focus();
		return false;
		}	
		if (d.DIA_PRIMEIRO_CHEQUE.value == "" || d.MES_PRIMEIRO_CHEQUE.value == "" || d.ANO_PRIMEIRO_CHEQUE.value == ""){
		alert("Digite a data completa do 1º Cheque!");	
		d.DIA_PRIMEIRO_CHEQUE.focus();
		return false;
		}	
		if (d.VALOR_TP2.value == ""){
		alert("Digite o valor do cheque!");	
		d.VALOR_TP2.focus();
		return false;
		}
}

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

		<span class="style2">Adicionar Pagamento: Cheque </span>
		<div id="linha_preta"></div>
  <%If Request.Form("QTD_CHEQUES") > 1 then%>
 <br /> 
 <span class="style3">Todos os valores preenchidos podem ser alterados!</span>
		<form method="post">
                    <table width="500" border="0" align="center" cellpadding="3" cellspacing="3">
                    <tr>
                        <td width="76" height="29">&nbsp;</td>
                        <td width="83"><div align="center">N&uacute;mero:</div></td>
                        <td width="176"><div align="center">Bom para:</div></td>
                        <td width="126"><div align="center">Valor:</div></td>
                      </tr>
					 			 
					  <%
					  Dim DIA_YY, MES_YY, ANO_YY, DATA_COMPLETA_YY, DIAS_SOMADOS, MES_ATUAL_VERIFICA_ANO_BISSEXTO
					  DATA_COMPLETA_YY = Cdate(Session("DATA_INICIAL"))
					  DIAS_SOMADOS = 0
					  For bi = 0 to Request.Form("QTD_CHEQUES")-1  %>
					  <tr>
                        <td width="76" height="29"><em><strong><%=bi+1%>&ordm; Cheque </strong></em></td>
                        <td width="83"><div align="center">
<input name="NUM_CHEQUES_<%=bi+1%>" type="text" value="<%=Session("PREFIXO_PRIMEIRO_CHEQUE")&(Session("NUM_PRIMEIRO_CHEQUE")+bi)%>" size="7" maxlength="25" />
                        </div></td>
                        <td width="176">
                          <div align="center">
						  <%
						DIA_YY = Day(DATA_COMPLETA_YY)
						MES_YY = Month(DATA_COMPLETA_YY)  
						ANO_YY = Year(DATA_COMPLETA_YY)
						'Response.Write(DATA_COMPLETA_YY)
						
						MES_ATUAL_VERIFICA_ANO_BISSEXTO	= month(DATA_COMPLETA_YY)
						
						if MES_ATUAL_VERIFICA_ANO_BISSEXTO = 2 then
							
							if year(DATA_COMPLETA_YY) Mod 4 = 0 then
								DATA_COMPLETA_YY = DATA_COMPLETA_YY + 29
							else
								DATA_COMPLETA_YY = DATA_COMPLETA_YY + 28
							end if							
						
						else
						
							DATA_COMPLETA_YY = DATA_COMPLETA_YY + meses(month(DATA_COMPLETA_YY))
						
						end if
					
						  
						  %>
<input name="BOM_PARA_DIA_<%=bi+1%>" type="text" value="<%=Day(Session("DATA_INICIAL"))%>" size="2" maxlength="2" />/<input name="BOM_PARA_MES_<%=bi+1%>" type="text" value="<%=MES_YY%>" size="2" maxlength="2" />/<input name="BOM_PARA_ANO_<%=bi+1%>" type="text" value="<%=ANO_YY%>" size="4" maxlength="4" />
                        </div></td>
                        <td width="126"><div align="center">R$ 
                          <input name="VALOR_CHEQUE_<%=bi+1%>" type="text" value="<%=Session("VALOR_TP2")%>" size="10" maxlength="35" />
                        </div></td>
                      </tr>
                      <%Next%>
					
					</table>
                    <p align="center">
                      <input type="submit" name="GRAVAR_DIVERSOS_CHEQUES_FINAL" value="Gravar" />
					  
				</p>
		</form>
<%else%>
				<%if Len(Request.Form("QTD_CHEQUES_TITULAR")) => 1 then%>
			
			<%if Request.Form("QTD_CHEQUES_TITULAR") = 1 then%>	
				<form method="post" name="Cheque1">
	
				 <table width="567" border="0" align="center" cellpadding="3" cellspacing="3">
             <tr>
              <td width="236">
              <div align="left">Nome Titular:</div>
             </td>
              <td width="310"><div align="left">
       
   				<select name="NOME" onchange="verificaNome(this,'Cheque1','NOME_OUTRO')">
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
              <td>
              <div align="left">Se for de terceiro grau de parentesco:</div>
              </td>
              <td><div align="left">
                <input name="SE_TERCEIRO" type="text" size="40" maxlength="15" />
              </div></td>
            </tr>
			<tr>
              <td>
              <div align="left">Fone:</div>
            </td>
              <td><div align="left">
                <input name="FONE" type="text" size="40" maxlength="20" />
              </div></td>
            </tr>
			<tr>
              <td>
              <div align="left">CPF do Titular:</div>
              </td>
              <td><div align="left">
                <input name="CPF" type="text" size="40" maxlength="20" />
              </div></td>
            </tr>
            <tr>
              <td><div align="left">Banco (C&oacute;d.):</div></td>
              <td><div align="left">
                <input name="BANCO" onKeyPress="mascara(this,soNumeros)" type="text" size="40" maxlength="8" />
              </div></td>
            </tr>
            <tr>
              <td><div align="left">Ag&ecirc;ncia:</div></td>
              <td><div align="left">
                <input name="AGENCIA" type="text" size="40" maxlength="35" />
              </div></td>
            </tr>
			            <tr>
              <td><div align="left">Conta Corrente:</div></td>
              <td><div align="left">
                <input name="CONTA_CORRENTE" type="text" size="40" maxlength="40" />
              </div></td>
            </tr>
			<tr>
              <td><div align="left">N&uacute;mero do Cheque:</div></td>
              <td><div align="left">
                <input name="NUMERO_CHEQUE" onKeyPress="mascara(this,soNumeros)" type="text" size="40" maxlength="40" />
              </div></td>
            </tr>
            <tr>
              <td><div align="left">Valor:</div></td>
              <td><div align="left">
                <input name="VALOR" type="text" size="40" maxlength="40" />
              </div></td>
            </tr>
			<tr>
              <td><div align="left">Bom para:</div></td>
              <td><div align="left">
                  <input name="BOM_PARA_DIA" type="text" size="2" maxlength="2" />
              /
              <input name="BOM_PARA_MES" type="text" size="2" maxlength="2" />
              /
              <input name="BOM_PARA_ANO" type="text" size="4" maxlength="4" />
              </div></td>
			</tr>
			  
            <tr>
              <td colspan="2"><div align="center">
                <input type="submit" name="GRAVAR_CHEQUE_INDIVIDUAL" onclick="return validaForm()" value="Gravar" />
             &nbsp; <span style="padding-top:10px">
             <input name="button3" type="button" onclick="history.go(-1)" value="Voltar" />
             </span></div></td>
            </tr>
            <tr>
              <td colspan="2">&nbsp;</td>
            </tr>
  </table>
		
</form>
			<%else%>
				<form method="post" name="addcheques_verios">
	
				 <table width="567" border="0" align="center" cellpadding="3" cellspacing="3">
           <tr>
              <td width="201">
              <div align="left">Quant. de Cheques:</div>
              </td>
              <td width="345"><div align="left">
                <input name="QTD_CHEQUES" value="<%=Request.Form("QTD_CHEQUES_TITULAR")%>" type="hidden" />
              <%=Request.Form("QTD_CHEQUES_TITULAR")%></div></td>
           </tr>
		     <tr>
              <td width="201">
              <div align="left">Nome Titular:</div>
              </td>
              <td width="345"><div align="left">
                <select name="NOME_TP2" onchange="verificaNome(this,'addcheques_verios','NOME_OUTRO')">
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
              <td>
              <div align="left">Se for de terceiro - Grau de Parentesco:</div>
              </td>
              <td><div align="left">
                <input name="SE_TERCEIRO_TP2" type="text" size="40" maxlength="10" />
              </div></td>
            </tr>
			<tr>
              <td>
              <div align="left">Fone:</div>
             </td>
              <td><div align="left">
                <input name="FONE_TP2" type="text" size="40" maxlength="15" />
              </div></td>
            </tr>
			<tr>
              <td>
              <div align="left">CPF do Titular:</div>
              </td>
              <td><div align="left">
                <input name="CPF_TP2" type="text" size="40" maxlength="20" />
              </div></td>
            </tr>
            <tr>
              <td><div align="left">Banco (C&oacute;d.):</div></td>
              <td><div align="left">
                <input name="BANCO_TP2" onKeyPress="mascara(this,soNumeros)" type="text" size="40" />
              </div></td>
            </tr>
            <tr>
              <td><div align="left">Ag&ecirc;ncia:</div></td>
              <td><div align="left">
                <input name="AGENCIA_TP2" type="text" size="40" maxlength="15" />
              </div></td>
            </tr>
			<tr>
              <td><div align="left">Conta Corrente:</div></td>
              <td><div align="left">
                <input name="CONTA_CORRENTE_TP2" type="text" size="40" maxlength="15" />
              </div></td>
            </tr>
            <tr>
              <td><div align="left">N&uacute;mero do <strong>1&ordm; Cheque:</strong></div></td>
              <td><div align="left">
                <input onkeypress="mascara(this,soNumeros)" name="NUM_PRIMEIRO_CHEQUE" type="text" size="5" maxlength="15" />
             &nbsp;<span class="style7">  (Somente n&uacute;meros</span><span class="style7">)</span></div></td>
            </tr>
			<tr>
              <td><div align="left">Bom para do <strong>1&ordm; Cheque:</strong></div></td>
              <td><div align="left">
                <input onkeypress="mascara(this,soNumeros)" name="DIA_PRIMEIRO_CHEQUE" type="text" size="2" maxlength="2" />
               / 
             <input onkeypress="mascara(this,soNumeros)" name="MES_PRIMEIRO_CHEQUE" type="text" size="2" maxlength="2" />
               / 
               <input onkeypress="mascara(this,soNumeros)" name="ANO_PRIMEIRO_CHEQUE" type="text" size="4" maxlength="4" />
              </div></td>
            </tr>
			<tr>
              <td><div align="left">Valor por Cheque:</div></td>
              <td><div align="left">
                <input name="VALOR_TP2" type="text" size="40" maxlength="15" />
              </div></td>
            </tr>
			  
            <tr>
              <td colspan="2"><div align="center" style="padding-top:10px">
                <input type="submit" name="DIVERSOS_CHEQUES" onclick="return validaForm2()" value="Avançar" /> 
               &nbsp; 
               <input name="button" type="button" onclick="history.go(-1)" value="Voltar" />
              </div></td>
            </tr>
            <tr>
              <td colspan="2">&nbsp;</td>
            </tr>
  </table>
		
</form>		
			<%end if%>
<%else%>
					<form method="post">
					  <table width="567" border="0" align="center" cellpadding="3" cellspacing="3">
            <tr>
              <td width="357"><div align="right">Quantidade de Cheques do Mesmo Titular</div></td>
              <td width="189"><div align="left">
                <select name="QTD_CHEQUES_TITULAR">
                  <option selected="selected" value="">---</option>
                  <option value="1">1</option>
                  <option value="2">2</option>
                  <option value="3">3</option>
                  <option value="4">4</option>
                  <option value="5">5</option>
                  <option value="6">6</option>
                  <option value="7">7</option>
                  <option value="8">8</option>
                  <option value="9">9</option>
                  <option value="10">10</option>
                  <option value="11">11</option>
                  <option value="12">12</option>
				  <option value="13">13</option>
				  <option value="14">14</option>
				   <option value="15">15</option>
				<option value="16">16</option>
				<option value="17">17</option>
				<option value="18">18</option>
				<option value="19">19</option>
				<option value="20">20</option>
                </select>
              </div></td>
            </tr>
			  
            <tr>
              <td colspan="2"><div align="center">
                <input type="submit" name="AVANCA_CHEQUE1" value="Avançar" />
             &nbsp; <span style="padding-top:10px">
             <input name="button2" type="button" onclick="history.go(-1)" value="Voltar" />
             </span></div></td>
            </tr>
            <tr>
              <td colspan="2">&nbsp;</td>
            </tr>
          </table>
		</form>
                    <p>
<%end if%>
<%end if%>
</p>
</div>
</td>
</tr>
</table>
<!-- #include file="rodape.asp" -->


</body>
</html>
